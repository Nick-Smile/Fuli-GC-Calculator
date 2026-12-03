# -*- coding: utf-8 -*-
"""福立 GC9790Plus .src 解析器（逆向所得格式）

文件结构
--------
0x00  "Version1.0"                         文件魔数
0x0C  int32  点数 n
0x10  float  显示窗 Ymax
0x14  float  显示窗 Ymin
0x18  float  显示窗 Xmax(分钟, 取整)
0x2C  int32  采样间隔相关(=20)
0x48  float32[n]  信号曲线（mV，步长 0.02 s）
0x48+4n 起：尾部元数据
    · 样品名 / 方法名 GBK 字符串
    · 组件表：6 条 × 48 B（name[12] + float×9；RT 在 +20，标定因子在 +36）
    · 标定点：N 条 × 20 B
    · 仪器方法参数块
    · int32 峰个数 + 峰表：k 条 × 124 B
    · 20 B 尾标（含 "FL" 与校验）
峰记录 124 B 字段（已用“起止点积分 vs 记录面积”交叉验证）
    +0  name[8] (GBK, 可空)
    +8  int32 标识
    +32 float RT(min)  +36 float 面积(mV·s)  +40 float 峰高(mV)
    +44 float 峰宽(min) +48 float ?        +52 float ?
    +68 int32 起点序号  +72 int32 终点序号
    +76 float 起点Y     +80 float 终点Y
    +84 float 标定因子
"""
import statistics
import struct
from array import array

MAGIC = b"Version1.0"
HDR = 0x48
REC = 124
TRAILER = 20
COMP_REC = 48
COMP_COUNT = 6


def _gbk(raw):
    return raw.decode('gbk', 'ignore').split('\x00')[0].strip()


def _printable_ascii(raw):
    s = raw.decode('latin-1')
    if '\x00' in s:
        s = s.split('\x00')[0]
    return all(32 <= ord(c) < 127 for c in s)



# 软件「峰面积」列的单位是 fA·s；文件里曲线单位是 mV，1 mV·s = 1000 fA·s
AREA_FA = 1000.0


def peak_area_fa(trace, dt, p, scale=AREA_FA):
    """用峰表里的积分起止点(软件里定的)做积分，复现软件峰面积(fA·s)。
    基线 = 起点Y 到 终点Y 的直线；只累加基线以上的面积。"""
    try:
        i0, i1 = int(p['start']), int(p['end'])
    except Exception:
        return 0.0
    n = len(trace)
    if i1 <= i0 or i0 < 0 or i1 >= n:
        return 0.0
    seg = trace[i0:i1 + 1]
    m = len(seg)
    if m < 2:
        return 0.0
    ys, ye = p.get('y_start'), p.get('y_end')
    if ys is None or ye is None:
        ys, ye = float(seg[0]), float(seg[-1])
    tot = 0.0
    for k in range(m):
        v = float(seg[k]) - (ys + (ye - ys) * k / (m - 1))
        if v > 0:
            tot += v
    return tot * dt * scale

class GCSrc:
    def __init__(self, path):
        self.path = path
        self.fname = path.split('\\')[-1]
        with open(path, 'rb') as f:
            self.b = f.read()
        b = self.b
        if not b.startswith(MAGIC):
            raise ValueError(f'不是 GC9790 .src 文件: {path}')
        self.size = len(b)
        self.n = struct.unpack('<i', b[0x0C:0x10])[0]
        self.y_max, self.y_min, self.x_max = struct.unpack('<3f', b[0x10:0x1C])
        self.interval_raw = struct.unpack('<i', b[0x2C:0x30])[0]
        self.data_end = HDR + self.n * 4
        if self.data_end > self.size:
            raise ValueError('点数超出文件长度')
        arr = array('f')
        arr.frombytes(b[HDR:self.data_end])
        self.trace = arr                     # 标准库 array('f')，与文件里的 float32 逐位一致
        self.tail_off = self.data_end
        self.tail = b[self.data_end:]
        # 0x2C 存的是采样间隔（毫秒）：20 → dt = 0.02 s（50 Hz）
        raw = int(self.interval_raw or 0)
        self.dt = (raw / 1000.0) if 1 <= raw <= 1000 else 0.02
        self.components = []
        self.peaks = []
        self.strings = []
        self.peak_table_off = None
        self.trailer = b[-TRAILER:]
        self._parse_strings()
        self._parse_components()
        self._parse_peak_table()
        self._fix_dt()

    # ---------- 尾部 GBK 字符串 ----------
    def _parse_strings(self):
        end = self.tail_off + len(self.tail)
        i = self.tail_off
        out = []
        while i < end:
            c = self.b[i]
            if c >= 0x81 or 32 <= c < 127:
                j = i
                while j < end and (self.b[j] >= 0x81 or 32 <= self.b[j] < 127):
                    j += 1
                raw = self.b[i:j]
                try:
                    s = raw.decode('gbk')
                except UnicodeDecodeError:
                    s = ''
                if len(s) >= 4 and any('\u4e00' <= ch <= '\u9fff' for ch in s) or (len(s) >= 8 and s.isprintable()):
                    out.append((i, s))
                i = j
            else:
                i += 1
        self.strings = out

    # ---------- 组件表 ----------
    def _parse_components(self):
        """组件表：紧邻排布的 48 B 记录（数量随方法不同，2~8 条）"""
        t = self.tail
        best = None
        for o in range(0, len(t) - COMP_REC * 2, 4):
            rows = []
            for k in range(8):
                p = o + k * COMP_REC
                if p + COMP_REC > len(t):
                    break
                rec = t[p: p + COMP_REC]
                name_raw = rec[:12].split(b'\x00')[0]
                if not name_raw or len(name_raw) > 11 or not _printable_ascii(name_raw):
                    break
                f = struct.unpack('<9f', rec[12:48])
                if not (0.01 <= f[2] <= 300) or f[6] < 0:
                    break
                rows.append(dict(name=name_raw.decode('latin-1'), rt=f[2],
                                 f50=f[5], factor=f[6], floats=f))
            if len(rows) >= 2 and (best is None or len(rows) > len(best[2])):
                best = (o, len(rows), rows)
        if best:
            self.comp_off = self.tail_off + best[0]
            self.components = best[2]
        else:
            self.comp_off = None

    # ---------- 峰表：从文件尾回推 ----------
    def _parse_peak_table(self):
        """峰表位于文件尾（尾标 20 B 之前），k 条 × 124 B，k 写在表前 4 B。
        用「记录中的起止点 + RT」反推采样间隔，dt 应≈0.02 s，以此剔除非峰表的假匹配。"""
        end = self.size - TRAILER
        cands = []
        for k in range(1, 400):
            start = end - REC * k
            if start - 4 < self.tail_off:
                break
            if struct.unpack('<i', self.b[start - 4:start])[0] != k:
                continue
            rows = [self._read_peak(start + i * REC) for i in range(k)]
            if any(r is None for r in rows):
                continue
            est = [r['rt'] * 60 / ((r['start'] + r['end']) / 2)
                   for r in rows if r['area'] > 0 and r['end'] > r['start'] > 0 and r['rt'] > 0.01]
            dt = statistics.median(est) if est else 0.02
            cands.append((abs(dt - 0.02), k, start, rows, dt))
        if cands:
            cands.sort(key=lambda x: (x[0], -x[1]))
            best = cands[0]
            self.peak_count, self.peak_table_off, self.peaks = best[1], best[2], best[3]
            # 只有文件头没给出合法采样间隔时，才用峰表反推的 dt
            if not (1 <= int(self.interval_raw or 0) <= 1000):
                self.dt = best[4]
        else:
            self.peak_count = 0
            self.peak_table_off = None
            self.peaks = []
        self.has_table = self.peak_table_off is not None
        for _p in self.peaks:
            _p['area_fa'] = peak_area_fa(self.trace, self.dt, _p)

    def _read_peak(self, p):
        rec = self.b[p:p + REC]
        if len(rec) < REC:
            return None
        name_raw = rec[:8].split(b'\x00')[0]
        try:
            name = name_raw.decode('gbk')
        except UnicodeDecodeError:
            return None
        rt, area, height, width, pct, extra = struct.unpack('<6f', rec[32:56])
        start, endi = struct.unpack('<2i', rec[68:76])
        ys, ye, factor = struct.unpack('<3f', rec[76:88])
        ok = (0.0 <= rt <= 300 and area >= 0 and height >= 0 and factor >= 0)
        if not ok:
            return None
        return dict(name=name.strip(), rt=rt, area=area, height=height,
                    width=width, pct=pct, extra=extra, start=start, end=endi,
                    y_start=ys, y_end=ye, factor=factor)

    # ---------- 采样间隔 ----------
    def _fix_dt(self):
        if 1 <= int(self.interval_raw or 0) <= 1000:   # 文件头已给出，直接信它
            return
        if getattr(self, 'has_table', False):
            return
        est = [p['rt'] * 60 / ((p['start'] + p['end']) / 2)
               for p in self.peaks if p['area'] > 0 and p['end'] > p['start'] > 0]
        if est:
            med = statistics.median(est)
            if 0.001 < med < 1:
                self.dt = med

    @property
    def run_minutes(self):
        return self.n * self.dt / 60

    @property
    def method_name(self):
        for off, s in self.strings:
            if '还原' in s or '离线' in s or '-' in s:
                pass
        cands = [s for _, s in self.strings if any('\u4e00' <= ch <= '\u9fff' for ch in s)]
        return cands

    def peak_by_name(self, name):
        for p in self.peaks:
            if p['name'] == name:
                return p
        return None

    def identify(self):
        """把未命名峰按组件表 RT 就近匹配（容差 rt_tol 分钟）"""
        for p in self.peaks:
            if p['name']:
                continue
            if not self.components:
                continue
            best = min(self.components, key=lambda c: abs(c['rt'] - p['rt']))
            p['suggest'] = best['name']
            p['suggest_dr'] = best['rt'] - p['rt']
        return self.peaks


def parse(path):
    return GCSrc(path)


# ===================== 便捷接口（给交互程序用） =====================

def sample_info(fname):
    """从 BF1-1008-1954-VL-AA+...-1TEA.src 解析通道/日期/时间/样品名"""
    stem = fname[:-4] if fname.lower().endswith('.src') else fname
    parts = stem.split('-')
    ch = parts[0] if parts else ''
    date = parts[1] if len(parts) > 1 else ''
    hm = parts[2] if len(parts) > 2 else ''
    sample = '-'.join(parts[3:]) if len(parts) > 3 else stem
    return dict(channel=ch, date=date, hm=hm, sample=sample)


def load(path, **_ignored):
    """读文件：只取软件里已经积分好的峰表（唯一可信来源，不做任何自动积分）。"""
    g = GCSrc(path)
    g.info = sample_info(g.fname)
    g.auto_used = False
    # 未命名峰按 RT 就近给建议
    for p in g.peaks:
        p.setdefault('auto', False)
        if not p['name'] and g.components:
            c = min(g.components, key=lambda c: abs(c['rt'] - p['rt']))
            p['suggest'] = c['name']
            p['suggest_dr'] = round(c['rt'] - p['rt'], 3)
    return g