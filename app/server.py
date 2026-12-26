# -*- coding: utf-8 -*-
"""GC9790Plus 峰解析与换算器 —— 本地服务（读取 .src 里的峰表，仅标准库 + openpyxl）

要点
  * 只读软件里已经积分的峰（峰表），不自己造峰；
  * 峰表里没命名的峰，按保留时间自动对到离线计算表里的产物；
  * 拖一个 FID 文件进来，自动把同一样品的 TCD 一起读（H2 在 TCD、碳产物在 FID）；
  * 面积口径：文件里存的是 mV·s，旧计算表里的面积 = 文件面积 × 10000（可调）。

API
  GET  /                     前端页面
  GET  /api/calib            离线计算表：进样体积/顶空体积/催化剂量 + 每个产物的 K
  GET  /calc                 TCD 手算页面（不读 .src，按峰面积直接换算）
  GET  /api/tcd_calc         TCD 手算参数（体积/时间/质量 + 每行产物 K、电子数、溶解系数）
  POST /api/tcd_calc         {config} -> 保存手算参数
  GET  /api/files?root=...   扫描目录（含配对键）
  GET  /api/analysis?path=   单样品分析（自动带出配对通道）
  POST /api/resolve          拖进来的文件名 -> 绝对路径
  POST /api/export           {rows, params} -> xlsx
  POST /api/show             {path} -> 资源管理器定位
"""
import json
import os
import re
import shutil
import socket
import sys
import tempfile
import threading
import subprocess
import time
import traceback
import webbrowser
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs, unquote

FROZEN = bool(getattr(sys, 'frozen', False))
HERE = os.path.dirname(os.path.abspath(__file__))
PROJ = os.path.dirname(HERE)

# 打包成 exe 后：代码/页面在 _MEIPASS，配置写在 exe 旁边，标定表写到 %APPDATA%
if FROZEN:
    BASE = getattr(sys, '_MEIPASS', HERE)
    APP_RES = os.path.join(BASE, 'app')
    EXE_DIR = os.path.dirname(os.path.abspath(sys.executable))
    CFG_DIR = os.path.join(os.environ.get('APPDATA') or EXE_DIR, 'GC9790Plus')
    try:
        os.makedirs(CFG_DIR, exist_ok=True)
    except Exception:                       # 权限受限的机器退回 exe 目录
        CFG_DIR = os.path.join(EXE_DIR, 'GC9790Plus')
        try:
            os.makedirs(CFG_DIR, exist_ok=True)
        except Exception:
            CFG_DIR = tempfile.gettempdir()
    SETTINGS = os.path.join(CFG_DIR, '设置.json')      # 配置不跟同步盘走：每台机器一份
else:
    BASE = PROJ
    APP_RES = HERE
    EXE_DIR = PROJ
    CFG_DIR = os.path.join(PROJ, 'data')
    SETTINGS = os.path.join(PROJ, '设置.json')
    sys.path.insert(0, os.path.join(PROJ, 'scripts'))


def _ensure_tempdir():
    """极少数机器 TEMP 不可写（或被杀软拦）：openpyxl 存 xlsx 要临时目录，这里兜底"""
    try:
        return tempfile.gettempdir()
    except Exception:
        pass
    for d in (os.path.join(EXE_DIR, 'tmp'), os.path.join(CFG_DIR, 'tmp')):
        try:
            os.makedirs(d, exist_ok=True)
            probe = os.path.join(d, '.probe')
            with open(probe, 'w', encoding='utf-8') as f:
                f.write('x')
            os.remove(probe)
            tempfile.tempdir = d
            print('临时目录不可用，改用', d)
            return d
        except Exception:
            continue
    return None


import gc_src
TMP_DIR = _ensure_tempdir()

PORT = 8756
LEGACY_ROOT = ''                      # 公开版不内置任何本机路径，数据目录由用户设置


def _log_exc(tag=''):
    """打包成窗口程序后没有 stderr，异常一律写到 CFG_DIR/error.log"""
    try:
        msg = traceback.format_exc()
    except Exception:
        msg = 'traceback 失败'
    body = '[%s] %s\n%s\n' % (time.strftime('%Y-%m-%d %H:%M:%S'), tag, msg)
    try:
        tmp = tempfile.gettempdir()
    except Exception:
        tmp = None
    for d in (CFG_DIR, EXE_DIR, tmp):
        try:
            os.makedirs(d, exist_ok=True)
            with open(os.path.join(d, 'error.log'), 'a', encoding='utf-8') as f:
                f.write(body)
            break
        except Exception:
            continue
    try:
        if sys.stderr:
            sys.stderr.write(msg)
    except Exception:
        pass


def load_settings():
    try:
        with open(SETTINGS, encoding='utf-8') as f:
            return json.load(f) or {}
    except Exception:
        return {}


def save_settings(d):
    try:
        with open(SETTINGS, 'w', encoding='utf-8') as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        _log_exc()


def _has_src(d, limit=400):
    """该目录（含子目录）里有没有 .src 文件"""
    n = 0
    for dp, dn, fs in os.walk(d):
        for f in fs:
            if f.lower().endswith('.src'):
                return True
        n += 1
        if n > limit:
            break
    return False


def detect_root():
    """数据目录：记住的 → exe 同目录/上层的 src、GC → 往上找含 .src 的目录 → 本机老路径 → 空"""
    here = EXE_DIR if FROZEN else PROJ
    r = load_settings().get('root') or ''
    if r and os.path.isdir(r):
        return r
    cands = [os.path.join(here, 'src'), os.path.join(here, 'GC'),
             os.path.join(here, 'data', 'src')]
    for cand in cands:
        if os.path.isdir(cand):
            return cand
    # 同步盘布局：exe 放在数据目录的子文件夹里（如 数据目录\某子文件夹\程序目录），往上找含 .src 的目录
    up = here
    for _ in range(4):
        up = os.path.dirname(up)
        if not up or up == os.path.dirname(up):
            break
        if _has_src(up):
            return up
    return ''


def remember_root(root):
    global DEFAULT_ROOT
    if root and os.path.isdir(root) and os.path.abspath(root) != os.path.abspath(DEFAULT_ROOT or ''):
        DEFAULT_ROOT = root
        d = load_settings()
        d['root'] = root
        save_settings(d)


DEFAULT_ROOT = detect_root()
OUT_DIR = os.path.join(PROJ, 'output')
DOCS_DIR = os.path.join(BASE, 'docs')        # 文档（README 里引用的说明）
# 不再内置任何 Excel：K 由用户按 docs/标准曲线导入须知.md 导入（data/calibration.json）
CALIB_XLSX = ''

AREA_COEF = 10000.0     # 文件面积(mV·s) × 系数 = 旧计算表口径的面积
RT_TOL = 1.0            # min，未命名峰按 RT 归到产物的容差（0.8 会把 CH4 边缘峰漏掉）
SWITCH_MIN = 2.8        # min，切阀时刻：H2 只在切阀前(TCD)，碳产物只在切阀后(FID)
H2_RT_TOL = 0.2         # min，H2 的 RT 漂移很小，只认 ±0.2（用 ±1.0 会把进样峰/切阀峰算成 H2）
MIN_AREA = 100.0        # 软件显示面积小于此值视为残余小峰，忽略

FID_CH = ('BF1', 'TF1', 'F1', 'B1')
TCD_CH = ('BT3', 'TT3', 'T3', 'B3')

# 未配置标准曲线时的占位 K（全 0：产量/选择性会显示「—」，并提示导入标准曲线）
K_FALLBACK = {k: 0.0 for k in ('H2', 'CH4', 'CO', 'C2H4', 'C2H6', 'C2H2')}
PRODUCT_FALLBACK = ['H2', 'CH4', 'CO', 'C2H4', 'C2H6', 'C2H2']

_cache = {}


# ---------------- 标定表（可多套，按年份自动选） ----------------
CAL_JSON = os.path.join(CFG_DIR, 'calibration.json')
# 打包后首次运行：把内置标定表复制到可写目录
if FROZEN:
    try:
        os.makedirs(CFG_DIR, exist_ok=True)
        for filename in ('calibration.json', 'tcd_calc.json', 'tcd_file.json'):
            seed = os.path.join(BASE, 'data', filename)
            dest = os.path.join(CFG_DIR, filename)
            if os.path.isfile(seed) and not os.path.exists(dest):
                shutil.copyfile(seed, dest)
    except Exception:
        _log_exc()
_CAL = None


def _read_xlsx(path):
    """从用户的离线计算表里读：进样体积、顶空体积、催化剂量、各产物 K。
    K 直接从「产量」那几行的公式里抠：=(B2/A2)*(B5/123456.7)/C2"""
    out = dict(vinj=0.1, vhs=67.0, mass_default=0.002, products=[],
               K=dict(K_FALLBACK), ok=False, note='')
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=False)
        ws = wb.active
        out['vinj'] = float(ws['A2'].value or 0.1)
        out['vhs'] = float(ws['B2'].value or 67)
        out['mass_default'] = float(ws['C2'].value or 0.002)
        hdr_row = None
        for r in range(1, min(ws.max_row, 80) + 1):
            vals = [ws.cell(r, c).value for c in range(1, 12)]
            if any(isinstance(v, str) and '产量' in v for v in vals):
                hdr_row = r
                break
        if hdr_row:
            cols = {}
            for c in range(1, 12):
                v = ws.cell(hdr_row, c).value
                if isinstance(v, str) and '产量' in v:
                    cols[c] = v.replace('产量', '').strip()
            for c, prod in cols.items():
                f = ws.cell(hdr_row + 1, c).value
                if isinstance(f, str):
                    nums = re.findall(r'/\s*([0-9][0-9.]*(?:[eE][+-]?\d+)?)', f)
                    big = [float(x) for x in nums if float(x) > 1e3]
                    if big:
                        out['K'][prod] = big[-1]
            out['products'] = list(cols.values())
        if not out['products']:
            out['products'] = list(PRODUCT_FALLBACK)
        out['ok'] = True
    except Exception as e:
        out['note'] = f'读取计算表失败：{type(e).__name__}: {e}，已用内置默认值'
    return out


CAL_NOTE = ('只有一套标准曲线：K（软件显示面积 ÷ K = 进样体积里的 μmol）。'
            '2 mg / 5 mg 只是算产量时假设的催化剂量不同（0.002 / 0.005 g），与 K 无关——'
            '换柱前后那两张计算表抽出来的 K 完全一致。页面上「高级」改 K 会覆盖这里的 K。')


def load_calib():
    """返回 {K: 唯一一套标准曲线, profiles: 催化剂量预设(2mg/5mg), default, ...}"""
    global _CAL
    if _CAL:
        return _CAL
    cfg = dict(
        K=dict(K_FALLBACK),
        profiles={
            '2mg': dict(name='2 mg 催化剂量', mass_g=0.002, source=''),
            '5mg': dict(name='5 mg 催化剂量', mass_g=0.005, source=''),
        },
        default='2mg',
        products=list(PRODUCT_FALLBACK), vinj=0.1, vhs=67.0,
        mass_default=0.002, ok=False, note='',
    )
    if os.path.exists(CAL_JSON):
        try:
            with open(CAL_JSON, encoding='utf-8') as f:
                saved = json.load(f)
            for k, v in (saved.get('K') or {}).items():
                if v not in ('', None):
                    cfg['K'][k] = float(v)
            for k, v in (saved.get('profiles') or {}).items():
                pr = cfg['profiles'].setdefault(k, dict(name=k, mass_g=None, source=''))
                if v.get('K'):                     # 个别预设可单独覆盖（默认不用）
                    pr['K'] = {kk: float(vv) for kk, vv in v['K'].items() if vv not in ('', None)}
                for fld in ('name', 'source', 'mass_g'):
                    if v.get(fld) is not None:
                        pr[fld] = v[fld]
            cfg['default'] = saved.get('default', cfg['default'])
            if saved.get('products'):
                cfg['products'] = saved['products']
            for fld in ('vinj', 'vhs'):
                if saved.get(fld):
                    cfg[fld] = saved[fld]
        except Exception as e:
            cfg['note'] = (cfg['note'] + f'；配置读取失败 {type(e).__name__}: {e}').strip('；')
    for pr in cfg['profiles'].values():            # 有效 K = 顶层 K（可被预设覆盖）
        pr['K'] = {**cfg['K'], **(pr.get('K') or {})}
    cfg['configured'] = any(float(v or 0) > 0 for v in cfg['K'].values())
    if not cfg['configured']:
        cfg['note'] = (cfg['note'] + '；未配置标准曲线：请按 docs/标准曲线导入须知.md 导入 K').strip('；')
    _CAL = cfg
    return cfg


def save_calib(body):
    global _CAL
    os.makedirs(os.path.dirname(CAL_JSON), exist_ok=True)
    cur = load_calib()
    K = dict(cur['K'])
    profs = {k: dict(name=v.get('name', k), mass_g=v.get('mass_g'), source=v.get('source', ''))
             for k, v in cur['profiles'].items()}
    for k, v in (body.get('profiles') or {}).items():
        pr = profs.setdefault(k, dict(name=k, mass_g=None, source=''))
        if v.get('K'):                             # 只有一套曲线：改 K 直接落到顶层
            K.update({kk: float(vv) for kk, vv in v['K'].items() if vv not in ('', None)})
            cur['profiles'].get(k, {}).pop('K', None)
        for fld in ('name', 'source', 'mass_g'):
            if v.get(fld) is not None:
                pr[fld] = v[fld]
    data = dict(_说明=CAL_NOTE, products=cur['products'], K=K, profiles=profs,
                default=cur['default'], vinj=cur['vinj'], vhs=cur['vhs'])
    if body.get('default'):
        data['default'] = body['default']
    with open(CAL_JSON, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    _CAL = None
    return load_calib()


# ---------------- TCD 手算模式（不读 .src，只按峰面积换算） ----------------
# 与双通道的 K 同一个口径：软件面积 ÷ K = 进样体积里的 μmol
TCD_CALC_JSON = os.path.join(CFG_DIR, 'tcd_calc.json')
TCD_DEFAULT = {
    'version': 1, 'vinj': 0.1, 'vcell': 70.0, 'vadded': 3.0,
    'timeh': 3.0, 'mass': 2.0, 'dissolve': False,
    'products': [
        {'name': 'H2', 'area': 0.0, 'K': 0.0, 'e': 2.0, 'kh': 0.019},   # 25 °C 纯水 液/气
        {'name': 'O2', 'area': 0.0, 'K': 0.0, 'e': 4.0, 'kh': 0.030},
        {'name': 'N2', 'area': 0.0, 'K': 0.0, 'e': 0.0, 'kh': 0.015},
    ],
}


def _as_float(v, d=0.0):
    try:
        return float(v)
    except Exception:
        return d


def load_tcd_calc():
    """TCD 手算参数：体积/时间/质量 + 每行产物的 K、电子数、溶解系数"""
    cfg = json.loads(json.dumps(TCD_DEFAULT))          # 深拷贝
    if os.path.exists(TCD_CALC_JSON):
        try:
            with open(TCD_CALC_JSON, encoding='utf-8') as f:
                saved = json.load(f)
            for k in ('vinj', 'vcell', 'vadded', 'timeh', 'mass'):
                if saved.get(k) is not None:
                    cfg[k] = _as_float(saved[k], cfg[k])
            cfg['dissolve'] = bool(saved.get('dissolve'))
            prods = saved.get('products')
            if isinstance(prods, list) and prods:
                cfg['products'] = [{'name': str(p.get('name') or ''),
                                    'area': _as_float(p.get('area'), None),
                                    'K': _as_float(p.get('K')),
                                    'e': _as_float(p.get('e')),
                                    'kh': _as_float(p.get('kh'))}
                                   for p in prods if isinstance(p, dict)]
        except Exception as e:
            cfg['note'] = '配置文件读取失败 %s: %s' % (type(e).__name__, e)
    cfg['ok'] = True
    return cfg


def save_tcd_calc(body):
    cfg = load_tcd_calc()
    cfg.pop('note', None)
    src = body if isinstance(body, dict) else {}
    for k in ('vinj', 'vcell', 'vadded', 'timeh', 'mass'):
        if src.get(k) is not None:
            cfg[k] = _as_float(src[k], cfg[k])
    if src.get('dissolve') is not None:
        cfg['dissolve'] = bool(src['dissolve'])
    prods = src.get('products')
    if isinstance(prods, list):
        clean = []
        for p in prods[:40]:
            if not isinstance(p, dict):
                continue
            clean.append({'name': str(p.get('name') or '')[:24],
                          'area': _as_float(p.get('area'), None),
                          'K': _as_float(p.get('K')),
                          'e': _as_float(p.get('e')),
                          'kh': _as_float(p.get('kh'))})
        if clean:
            cfg['products'] = clean
    os.makedirs(os.path.dirname(TCD_CALC_JSON), exist_ok=True)
    with open(TCD_CALC_JSON, 'w', encoding='utf-8') as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
    return cfg


def year_of(path):
    s = str(path).replace('\\', '/')
    m = re.search(r'(20\d\d)[01]\d[0-3]\d', s)
    if m:
        return int(m.group(1))
    m = re.search(r'(20\d\d)', s)
    return int(m.group(1)) if m else None


def pick_profile(cal, year=None):
    """默认预设固定为 2mg（与年份无关），界面可手动切换；K 始终是同一套"""
    return cal['default'] if cal['default'] in cal['profiles'] else list(cal['profiles'])[0]


def channel_family(ch):
    ch = (ch or '').upper()
    if ch in FID_CH:
        return 'FID'
    if ch in TCD_CH:
        return 'TCD'
    return '?'


def product_channel(prod):
    return 'TCD' if prod.upper().startswith('H2') else 'FID'


# ---------------- TCD 模式 · 读文件（TCD-Only） ----------------
# 只读 TCD 通道，不判断切阀；峰按 RT 表归到 H2 / O2 / N2。
# 扣空气 = 用空气基准文件的 O2/N2 面积比，把空气带进来的 O2 从样品里减掉：
#     A(O2)校正 = A(O2) − A(N2) × ratio，ratio = A(O2,空气) / A(N2,空气)
TCD_FILE_JSON = os.path.join(CFG_DIR, 'tcd_file.json')
TCD_FILE_MODES = [('air', '扣空气'), ('none', '不扣'), ('calc', '计算器')]
TCD_FILE_GASES = ('H2', 'O2', 'N2')
TCD_FILE_KH = {'H2': 0.019, 'O2': 0.030}        # 25 °C 纯水，液/气
TCD_FILE_RT = {'H2': 2.50, 'O2': 3.45, 'N2': 3.88}


def tcd_sub_mode(cfg):
    """读文件页面的扣减方式：扣空气 / 不扣（计算器模式不会走到这里）"""
    return 'none' if cfg.get('last_mode') == 'none' else 'air_sub'


def tcd_file_default():
    """文件模式的默认配置：参数和 K 第一次从计算器那份拷过来，之后各存各的"""
    calc = load_tcd_calc()
    K = {str(p.get('name') or '').upper(): _as_float(p.get('K')) for p in calc.get('products') or []}
    return {
        'version': 1, 'last_mode': 'air', 'dir': '',
        'rt': dict(TCD_FILE_RT), 'rt_tol': 0.15, 'min_area': 100.0,
        'air': {'path': '', 'fname': '', 'A_O2': 0.0, 'A_N2': 0.0, 'ratio': 0.0,
                'stamp': '', 'rt_O2': 0.0, 'rt_N2': 0.0},
        'params': {'vinj': _as_float(calc.get('vinj'), 0.1),
                   'vcell': _as_float(calc.get('vcell'), 70.0),
                   'vadded': _as_float(calc.get('vadded'), 3.0),
                   'timeh': _as_float(calc.get('timeh'), 3.0),
                   'mass': _as_float(calc.get('mass'), 2.0),
                   'dissolve': bool(calc.get('dissolve'))},
        'K': {'H2': K.get('H2', 0.0), 'O2': K.get('O2', 0.0)},
    }


def _merge_tcd_file(cfg, src):
    """把 src 里的已知字段并进 cfg（未知字段忽略，缺失字段保留）"""
    if not isinstance(src, dict):
        return cfg
    if src.get('last_mode') in ('air', 'none', 'calc'):
        cfg['last_mode'] = src['last_mode']
    if isinstance(src.get('dir'), str):
        cfg['dir'] = src['dir'].strip()[:400]
    rt = src.get('rt')
    if isinstance(rt, dict):
        for g in TCD_FILE_GASES:
            v = _as_float(rt.get(g), cfg['rt'][g])
            if 0 < v < 60:
                cfg['rt'][g] = v
    tol = _as_float(src.get('rt_tol'), 0.0)
    if 0.01 <= tol <= 5:
        cfg['rt_tol'] = tol
    if src.get('min_area') is not None:
        cfg['min_area'] = max(0.0, _as_float(src['min_area'], cfg['min_area']))
    air = src.get('air')
    if isinstance(air, dict):
        cfg['air'] = {'path': str(air.get('path') or '')[:400],
                      'fname': str(air.get('fname') or '')[:200],
                      'A_O2': _as_float(air.get('A_O2')),
                      'A_N2': _as_float(air.get('A_N2')),
                      'ratio': _as_float(air.get('ratio')),
                      'stamp': str(air.get('stamp') or '')[:40],
                      'rt_O2': _as_float(air.get('rt_O2')),
                      'rt_N2': _as_float(air.get('rt_N2'))}
    pr = src.get('params')
    if isinstance(pr, dict):
        for k in ('vinj', 'vcell', 'vadded', 'timeh', 'mass'):
            if pr.get(k) is not None:
                cfg['params'][k] = _as_float(pr[k], cfg['params'][k])
        if pr.get('dissolve') is not None:
            cfg['params']['dissolve'] = bool(pr['dissolve'])
    K = src.get('K')
    if isinstance(K, dict):
        for g in ('H2', 'O2'):
            if K.get(g) is not None:
                cfg['K'][g] = max(0.0, _as_float(K[g], cfg['K'][g]))
    return cfg


def load_tcd_file():
    cfg = tcd_file_default()
    try:
        with open(TCD_FILE_JSON, encoding='utf-8') as f:
            return _merge_tcd_file(cfg, json.load(f))
    except Exception:
        return cfg


def save_tcd_file(body):
    cfg = _merge_tcd_file(load_tcd_file(), body)
    try:
        os.makedirs(os.path.dirname(TCD_FILE_JSON), exist_ok=True)
        with open(TCD_FILE_JSON, 'w', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        _log_exc()
    return cfg


def _is_tcd_name(fname):
    return (fname.split('-')[0] or '').upper() in TCD_CH


def _tcd_date8(dirpath, mmdd, mtime):
    """样品的日期（YYYYMMDD）：先看文件夹名，文件夹没日期就用「文件名里的月日 + 修改时间的年份」"""
    s = (dirpath or '').replace('\\', '/')
    m = re.search(r'(20\d\d)[-_./]?([01]\d)[-_./]?([0-3]\d)', s)
    if m:
        return int(m.group(1) + m.group(2) + m.group(3))
    t = str(mmdd or '')
    if len(t) == 4 and t.isdigit() and 1 <= int(t[:2]) <= 12 and 1 <= int(t[2:]) <= 31:
        try:
            y = time.localtime(mtime).tm_year
        except (OSError, ValueError, TypeError):
            return 0
        return y * 10000 + int(t)
    return 0


def tcd_scan(root):
    """扫描目录（含子目录）下 TCD 通道的 .src"""
    root = os.path.abspath(root or '')
    out = []
    if not os.path.isdir(root):
        return out
    for dp, dn, fs in os.walk(root):
        dn.sort()
        for f in sorted(fs):
            if not f.lower().endswith('.src') or not _is_tcd_name(f):
                continue
            fp = os.path.join(dp, f)
            try:
                st = os.stat(fp)
            except OSError:
                continue
            info = gc_src.sample_info(f)
            out.append(dict(path=fp, fname=f, dir=dp, reldir=os.path.relpath(dp, root),
                            sample=info['sample'], date=info['date'], hm=info['hm'],
                            channel=info['channel'], d8=_tcd_date8(dp, info['date'], st.st_mtime),
                            size=st.st_size, mtime=int(st.st_mtime)))
            if len(out) >= 3000:
                break
        if len(out) >= 3000:
            break
    out.sort(key=lambda r: (-r['mtime'], r['fname']))
    return out


def tcd_tree(root):
    """TCD 文件按真实目录结构分组（左侧「按日期 / 文件夹」两个视图共用）"""
    root = os.path.abspath(root or '')
    files = tcd_scan(root)
    bydir = {}
    for f in files:
        bydir.setdefault(f['reldir'], []).append(dict(
            path=f['path'], fname=f['fname'], sample=f['sample'],
            date=f['date'], hm=f['hm'], d8=f['d8'], mtime=f['mtime'], size=f['size']))
    dirs = []
    for rel, samples in bydir.items():
        s = rel.replace('\\', '/')
        m = re.search(r'(20\d\d)[-_./]?([01]\d)[-_./]?([0-3]\d)', s)
        date = int(m.group(1) + m.group(2) + m.group(3)) if m else 0
        dirs.append(dict(reldir=rel, name=os.path.basename(rel) or rel, date=date,
                         samples=sorted(samples, key=lambda x: (x['hm'], x['fname']))))
    dirs.sort(key=lambda d: d['reldir'])
    return dict(root=root, dirs=dirs, files=files, n=len(files))


def tcd_pick(g, cfg):
    """按 RT 窗口把峰归到 H2 / O2 / N2；返回 ({gas: {rt, area}}, [没归类的 rt])"""
    rt = cfg.get('rt') or {}
    tol = _as_float(cfg.get('rt_tol'), 0.15) or 0.15
    mina = _as_float(cfg.get('min_area'), 100.0)
    hits, extra = {}, []
    for p in g.peaks:
        area = _as_float(p.get('area_fa'))
        if area < mina:
            continue
        gas = None
        for name in TCD_FILE_GASES:
            c = _as_float(rt.get(name))
            if c > 0 and abs(p['rt'] - c) <= tol:
                gas = name
                break
        if gas is None:
            extra.append(round(p['rt'], 3))
            continue
        row = dict(rt=round(p['rt'], 3), area=round(area, 1))
        if gas not in hits or row['area'] > hits[gas]['area']:
            hits[gas] = row
    return hits, extra


def tcd_air_read(path, cfg):
    """读空气文件，返回 O2/N2 面积和比值（ratio = A_O2 / A_N2）"""
    if not path or not os.path.isfile(path):
        raise ValueError('找不到这个文件：%s' % (path or '（空）'))
    g = gc_src.load(path)
    hits, _ = tcd_pick(g, cfg)
    o2, n2 = hits.get('O2'), hits.get('N2')
    if not (o2 and n2):
        # 空气里只有 O2、N2 两个峰：窗口没对上就取面积最大的两个，先出的当 O2
        mina = _as_float(cfg.get('min_area'), 100.0)
        ps = [p for p in g.peaks if _as_float(p.get('area_fa')) >= mina]
        big = sorted(ps, key=lambda p: -_as_float(p.get('area_fa')))[:2]
        big.sort(key=lambda p: p['rt'])
        if len(big) < 2:
            raise ValueError('这个文件里找不到两个峰（O2、N2）')
        o2 = dict(rt=round(big[0]['rt'], 3), area=round(_as_float(big[0]['area_fa']), 1))
        n2 = dict(rt=round(big[1]['rt'], 3), area=round(_as_float(big[1]['area_fa']), 1))
    if n2['area'] <= 0:
        raise ValueError('N2 峰面积是 0，算不出比例')
    info = gc_src.sample_info(g.fname)
    stamp = ('%s-%s' % (info.get('date') or '', info.get('hm') or '')).strip('-')
    return dict(path=os.path.abspath(path), fname=g.fname,
                A_O2=o2['area'], A_N2=n2['area'],
                ratio=round(o2['area'] / n2['area'], 6),
                rt_O2=o2['rt'], rt_N2=n2['rt'], stamp=stamp)


def tcd_file_row(path, cfg):
    """一个样品：归峰 → 扣空气 → 换算"""
    g = gc_src.load(path)
    info = gc_src.sample_info(g.fname)
    hits, extra = tcd_pick(g, cfg)
    area = {k: (hits[k]['area'] if hits.get(k) else 0.0) for k in TCD_FILE_GASES}

    pr = cfg.get('params') or {}
    vinj = _as_float(pr.get('vinj'), 0.1)
    vcell = _as_float(pr.get('vcell'), 70.0)
    vadded = _as_float(pr.get('vadded'), 3.0)
    timeh = _as_float(pr.get('timeh'), 3.0)
    mass = _as_float(pr.get('mass'), 2.0)
    dissolve = bool(pr.get('dissolve'))
    vhead = max(vcell - vadded, 0.0)

    air = cfg.get('air') or {}
    ratio = _as_float(air.get('ratio'))
    mode = tcd_sub_mode(cfg)
    sub = ratio * area['N2'] if (mode == 'air_sub' and ratio > 0) else 0.0
    o2c = area['O2'] - sub
    if o2c < 0:
        o2c = 0.0

    row = dict(path=path, fname=g.fname, sample=info.get('sample', ''),
               date=info.get('date', ''), hm=info.get('hm', ''),
               rt={k: (hits[k]['rt'] if hits.get(k) else None) for k in TCD_FILE_GASES},
               area=area, sub=round(sub, 1), o2c=round(o2c, 1), extra=extra,
               mode=mode, vhead=round(vhead, 4),
               detail=([dict(gas=k, rt=hits[k]['rt'], area=hits[k]['area']) for k in TCD_FILE_GASES
                        if hits.get(k)] +
                       [dict(gas='', rt=x, area=None) for x in extra]))
    oxygen_ok = 'O2' in hits and (mode == 'none' or ('N2' in hits and ratio > 0))
    if not oxygen_ok:
        row['o2c'] = None
    for gas in TCD_FILE_GASES:
        if gas not in hits:
            row['area'][gas] = None
    for gas, a in (('H2', area['H2']), ('O2', o2c)):
        K = _as_float((cfg.get('K') or {}).get(gas))
        kh = TCD_FILE_KH.get(gas, 0.0)
        valid = gas in hits and (gas != 'O2' or oxygen_ok)
        if valid and K > 0 and vinj > 0 and vcell >= vadded >= 0 and (vhead > 0 or (dissolve and kh * vadded > 0)):
            n_inj = a / K
            c = n_inj / vinj
            vdiss = kh * vadded if dissolve else 0.0
            n = c * (vhead + vdiss)
            yg = n * 1000.0 / mass if mass > 0 else None
            rate = n / timeh if timeh > 0 else None
        else:
            n_inj = c = n = yg = rate = None
        row[gas] = dict(n_inj=n_inj, c=c, n=n, yg=yg, rate=rate, K=K, a=a)
    h, o = row['H2']['n'], row['O2']['n']
    row['h2_o2'] = h / o if h is not None and o is not None and o > 0 else None
    return row


def tcd_export_bytes(rows, cfg):
    """TCD 文件模式的导出：结果 / 峰明细 / 参数 三张表"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    import io
    head_font = Font(bold=True)
    head_fill = PatternFill('solid', fgColor='EAF1F8')
    ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)

    def deco(ws, widths):
        for c in ws[1]:
            c.font = head_font
            c.fill = head_fill
            c.alignment = ctr
        for i, wd in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = wd
        ws.freeze_panes = 'A2'

    wb = Workbook()
    ws = wb.active
    ws.title = '结果'
    ws.append(['样品', '文件', '日期', '时间', 'H2 面积', 'O2 面积', 'O2 校正', 'N2 面积',
               'H2 μmol/g', 'O2 μmol/g', 'H2 μmol/h', 'O2 μmol/h', 'H2/O2 摩尔比'])
    for r in rows:
        ws.append([r.get('sample') or r.get('fname'), r.get('fname'), r.get('date'),
                   _hhmm(r.get('hm')), r['area']['H2'], r['area']['O2'], r.get('o2c', 0),
                   r['area']['N2'], r['H2'].get('yg'), r['O2'].get('yg'),
                   r['H2'].get('rate'), r['O2'].get('rate'), r.get('h2_o2')])
        ws.cell(ws.max_row, 13).number_format = '0.0000'
    deco(ws, [30, 40, 8, 8, 14, 14, 12, 14, 12, 12, 15, 15, 18])

    ws2 = wb.create_sheet('峰明细')
    ws2.append(['样品', '文件', '气体', 'RT/min', '面积(fA·s)', '备注'])
    for r in rows:
        for d in r.get('detail') or []:
            note = ''
            if d.get('gas') == 'O2' and r.get('mode') == 'air_sub':
                note = '已扣空气' if r.get('o2c') is not None else '未扣，检查空气基准和 N2 峰'
            elif not d.get('gas'):
                note = '未归类'
            ws2.append([r.get('sample') or r.get('fname'), r.get('fname'),
                        d.get('gas') or '—', d.get('rt'), d.get('area'), note])
    deco(ws2, [30, 40, 8, 10, 15, 28])

    ws3 = wb.create_sheet('参数')
    ws3.append(['项', '值'])
    air = cfg.get('air') or {}
    plist = [('平均速率 μmol/h', '体系总量 μmol ÷ 反应时间 h'), ('H2/O2', 'H2 总量 ÷ O2 总量，氧为零或缺数据时留空'), ('模式', '不扣' if tcd_sub_mode(cfg) == 'none' else '扣空气'),
             ('空气基准', air.get('fname') or (air.get('path') or '（没有）')),
             ('空气 O2 面积', air.get('A_O2')), ('空气 N2 面积', air.get('A_N2')),
             ('N2/O2', (round(1 / air['ratio'], 4) if air.get('ratio') else '')),
             ('进样体积/mL', cfg['params'].get('vinj')),
             ('反应池体积/mL', cfg['params'].get('vcell')),
             ('加入体积/mL', cfg['params'].get('vadded')),
             ('顶空体积/mL', max(cfg['params'].get('vcell', 0) - cfg['params'].get('vadded', 0), 0)),
             ('反应时间/h', cfg['params'].get('timeh')),
             ('催化剂质量/mg', cfg['params'].get('mass')),
             ('计入溶解态', '是' if cfg['params'].get('dissolve') else '否'),
             ('K(H2)', cfg['K'].get('H2')), ('K(O2)', cfg['K'].get('O2')),
             ('RT 容差/min', cfg.get('rt_tol')), ('最小面积', cfg.get('min_area'))]
    for g in TCD_FILE_GASES:
        plist.append(('RT 中心 ' + g, cfg['rt'].get(g)))
    for k, v in plist:
        ws3.append([k, v])
    deco(ws3, [22, 46])

    bio = io.BytesIO()
    wb.save(bio)
    stamp = time.strftime('%Y%m%d_%H%M')
    return (bio.getvalue(), 'TCD_export_%s.xlsx' % stamp,
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ---------------- 文件扫描与配对 ----------------
def scan(root):
    root = os.path.abspath(root)
    rows = []
    for dirpath, dirnames, files in os.walk(root):
        dirnames.sort()
        for f in sorted(files):
            if not f.lower().endswith('.src'):
                continue
            p = os.path.join(dirpath, f)
            info = gc_src.sample_info(f)
            rows.append(dict(path=p, fname=f, reldir=os.path.relpath(dirpath, root),
                             channel=info['channel'],
                             family=channel_family(info['channel']),
                             date=info['date'], hm=info['hm'], sample=info['sample'],
                             key='|'.join([os.path.dirname(p), info['date'], info['hm'], info['sample']]),
                             size=os.path.getsize(p)))
    # 配对：同一 key 下，FID/TCD 各留一个
    groups = {}
    for r in rows:
        groups.setdefault(r['key'], []).append(r)
    for r in rows:
        mates = [m for m in groups[r['key']] if m is not r and m['family'] != r['family']]
        r['partner'] = mates[0]['path'] if mates else ''
        r['partner_ch'] = mates[0]['channel'] if mates else ''
    return rows


def mass_from_name(sample):
    """从样品名里读催化剂量（mg）：取第一处 mg 前的数字；返回 (g, 标签, 全部匹配)"""
    ms = re.findall(r'(\d+(?:\.\d+)?)\s*mg', sample or '', re.I)
    if ms:
        return float(ms[0]) / 1000.0, ms[0] + 'mg', [m + 'mg' for m in ms]
    return None, '', []


def tree(root):
    """按真实目录结构返回（文件夹视图 + 最新视图共用）：每个目录下的样品组"""
    root = os.path.abspath(root)
    rows = scan(root)
    groups = {}
    for r in rows:
        groups.setdefault(r['key'], []).append(r)
    bydir = {}
    for key, g in groups.items():
        d = os.path.dirname(g[0]['path'])
        rel = os.path.relpath(d, root)
        fid = next((x for x in g if x['family'] == 'FID'), None)
        tcd = next((x for x in g if x['family'] == 'TCD'), None)
        pick = fid or tcd or g[0]
        bydir.setdefault(rel, []).append(dict(
            key=key, sample=g[0]['sample'], date=g[0]['date'], hm=g[0]['hm'],
            fid=fid['path'] if fid else '', tcd=tcd['path'] if tcd else '',
            path=pick['path'], n=len(g)))
    dirs = []
    for rel, samples in bydir.items():
        s = rel.replace('\\', '/')
        m = re.search(r'(20\d\d)[-_./]?([01]\d)[-_./]?([0-3]\d)', s)
        date = int(m.group(1) + m.group(2) + m.group(3)) if m else 0
        dirs.append(dict(reldir=rel, name=os.path.basename(rel) or rel, date=date,
                         samples=sorted(samples, key=lambda x: x['hm'], reverse=True)))
    dirs.sort(key=lambda d: d['reldir'])
    return dict(root=root, dirs=dirs, n=len(rows), n_samples=len(groups))


def build_analysis(path, coef=AREA_COEF, tol=RT_TOL, min_area=MIN_AREA, calib=None,
                   rows=None, with_trace=True, profile=None):
    calib = calib or load_calib()
    src = os.path.abspath(path)
    year = year_of(src)
    prof = profile if profile in calib['profiles'] else pick_profile(calib, year)
    Ksel = calib['profiles'][prof]['K']
    if rows is None:
        rows = scan(os.path.dirname(src))
    me = next((r for r in rows if os.path.normcase(r['path']) == os.path.normcase(src)), None)
    if me is None:
        info = gc_src.sample_info(os.path.basename(src))
        me = dict(path=src, fname=os.path.basename(src), channel=info['channel'],
                  family=channel_family(info['channel']), date=info['date'],
                  hm=info['hm'], sample=info['sample'], partner='')
    targets = [me]
    if me.get('partner'):
        pm = next((r for r in rows if os.path.normcase(r['path']) == os.path.normcase(me['partner'])), None)
        if pm:
            targets.append(pm)

    channels = []
    for t in targets:
        g = gc_src.load(t['path'], auto=False)
        ch = dict(path=t['path'], fname=t['fname'], channel=t['channel'],
                  family=t['family'], n=g.n, dt=g.dt, run_min=g.run_minutes,
                  has_table=g.has_table,
                  components=[dict(name=c['name'], rt=c['rt'], factor=c['factor'])
                              for c in g.components],
                  peaks=[dict(name=p['name'], rt=p['rt'], area=p['area'], height=p['height'],
                              width=p['width'], pct=p['pct'], conc=p['extra'],
                              factor=p['factor'], start=p['start'], end=p['end'],
                              area_fa=p.get('area_fa', 0.0),
                              y_start=p.get('y_start'), y_end=p.get('y_end'))
                         for p in g.peaks])
        ch['trace'] = [round(float(v), 4) for v in g.trace] if g.n <= 80000 else \
                      [round(float(v), 4) for v in g.trace[::2]]
        ch['step'] = 1 if g.n <= 80000 else 2
        if not with_trace:
            ch.pop('trace')
        channels.append(ch)

    # 产物 RT：优先用该文件的组件表，其次用内置默认
    rt_of = {}
    for ch in channels:
        for c in ch['components']:
            rt_of.setdefault(c['name'], c['rt'])
    rt_of.setdefault('H2', 2.196)

    # 每个峰：命名 -> 自动按 RT 对产物
    allpeaks = []
    for ch in channels:
        for p in ch['peaks']:
            if p['area'] <= 0:
                continue
            p = dict(p)
            p['channel'] = ch['channel']
            p['family'] = ch['family']
            # 切阀之后 TCD 通道不可能再出 H2，这种峰是阀门动作引起的假峰
            p['artifact'] = bool(ch['family'] == 'TCD' and p['rt'] > SWITCH_MIN)
            p['area_file'] = p['area']          # 文件里存的原始字段（不是面积单位 fA·s）
            # 峰面积(fA·s)：用软件里定好的积分起止点做积分，复现「峰面积」列
            if p.get('area_fa') and p['area_fa'] > 0:
                p['area_disp'] = p['area_fa']
                p['area_src'] = 'int'
            elif p.get('conc') and p.get('factor'):
                p['area_disp'] = p['conc'] / p['factor']
                p['area_src'] = 'conc'
            else:
                p['area_disp'] = p['area'] * coef
                p['area_src'] = 'coef'
            p['src'] = '软件命名' if p['name'] else ''
            if not p['name']:
                best, bd = None, 1e9
                for prod in calib['products']:
                    rt = rt_of.get(prod)
                    if rt is None:
                        continue
                    if p['family'] != '?' and product_channel(prod) != p['family']:
                        continue          # H2 只在 TCD，碳产物只在 FID
                    if prod == 'H2':
                        if p['rt'] > SWITCH_MIN:
                            continue      # 切阀后不可能有 H2
                        if abs(rt - p['rt']) > H2_RT_TOL:
                            continue      # H2 的 RT 几乎不漂，放宽会把进样峰算成 H2
                    elif p['rt'] < SWITCH_MIN:
                        continue          # 切阀前 FID 段没有碳产物
                    d = abs(rt - p['rt'])
                    if d < bd:
                        best, bd = prod, d
                if best and bd <= tol:
                    p['name'] = best
                    p['src'] = '按RT自动匹配'
                    p['drt'] = round(bd, 3)
            allpeaks.append(p)

    # 汇总到产物：同一产物优先取指定通道
    products = []
    for prod in calib['products']:
        want = product_channel(prod)
        cands = [p for p in allpeaks if p['name'] == prod and p['area_disp'] >= min_area
                 and (p['family'] == want or p['family'] == '?')
                 and not p.get('artifact')
                 and ((p['rt'] <= SWITCH_MIN and
                       (rt_of.get('H2') is None or abs(p['rt'] - rt_of['H2']) <= H2_RT_TOL))
                      if prod == 'H2' else (p['rt'] >= SWITCH_MIN))]
        if not cands:
            products.append(dict(name=prod, rt=rt_of.get(prod), channel=want, peak=None))
            continue
        cands.sort(key=lambda p: (p['family'] != want, -p['area_disp']))
        products.append(dict(name=prod, rt=rt_of.get(prod), channel=cands[0]['family'],
                             peak=cands[0]))

    mass, mass_tag, mass_all = mass_from_name(me['sample'])
    return dict(
        sample=me['sample'], dir=os.path.dirname(src), date=me['date'], hm=me['hm'],
        channels=channels, peaks=allpeaks, products=products,
        calib=dict(products=calib['products'], K=Ksel, vinj=calib['vinj'],
                   vhs=calib['vhs'], mass_default=calib['mass_default'],
                   ok=calib['ok'], note=calib['note'], source=CALIB_XLSX,
                   profile=prof, profile_name=calib['profiles'][prof].get('name', prof),
                   profiles={k: v.get('name', k) for k, v in calib['profiles'].items()},
                   allK={k: v.get('K') for k, v in calib['profiles'].items()},
                   default=calib['default'],
                   year=year),
        defaults=dict(vinj=calib['vinj'], vhs=calib['vhs'], time=3.0,
                      mass=mass if mass else 0.002,      # g，读不出来按 2 mg
                      mass_mg=round((mass or 0.002) * 1000, 4),
                      mass_tag=mass_tag, mass_from_file=bool(mass),
                      mass_all=mass_all,
                      coef=coef, tol=tol, min_area=min_area),
    )


# ---------------- 换算与批量 ----------------
CATOMS = {'H2': 0, 'CH4': 1, 'CO': 1, 'C2H4': 2, 'C2H6': 2, 'C2H2': 2}
ELECTRONS = {'H2': 2, 'CH4': 8, 'CO': 2, 'C2H4': 12, 'C2H6': 14, 'C2H2': 10}


def row_from_analysis(a, params):
    """把一次分析折算成一行（汇总表用）"""
    K = a['calib']['K']
    vinj = float(params.get('vinj', a['defaults']['vinj']) or 0.1)
    vhs = float(params.get('vhs', a['defaults']['vhs']) or 67)
    time = float(params.get('time', a['defaults']['time']) or 3)
    mass = params.get('mass', a['defaults']['mass'])
    try:
        mass = float(mass) if mass not in (None, '', 0) else None
    except Exception:
        mass = None
    by = {}
    for p in a['products']:
        pk = p.get('peak')
        if not pk:
            continue
        area = pk['area_disp']
        k = K.get(p['name'], 0)
        umol = ((vhs / vinj) * (area / k)) if k > 0 else None
        umol_g = (umol / mass) if (umol is not None and mass) else None
        by[p['name']] = dict(area=round(area, 3), rt=round(pk['rt'], 4),
                             src=pk.get('src', ''), channel=pk.get('family', ''),
                             umol=umol,
                             umol_g=round(umol_g, 6) if umol_g is not None else None,
                             rate=round(umol_g / time, 6) if (umol_g is not None and time) else None)
    tot = sum(v['umol'] for v in by.values() if v['umol'] is not None)
    totC = sum(v['umol'] * CATOMS.get(k, 0) for k, v in by.items() if v['umol'] is not None)
    totE = sum(v['umol'] * ELECTRONS.get(k, 0) for k, v in by.items() if v['umol'] is not None)
    for k, v in by.items():
        nc = CATOMS.get(k, 0)
        ne = ELECTRONS.get(k, 0)
        v['sel'] = round(v['umol'] / tot * 100, 2) if (tot and v['umol'] is not None) else None
        v['selC'] = round(v['umol'] * nc / totC * 100, 2) if (totC and nc and v['umol'] is not None) else None
        v['selE'] = round(v['umol'] * ne / totE * 100, 2) if (totE and ne and v['umol'] is not None) else None
    return dict(sample=a['sample'], dir=a['dir'], date=a['date'], hm=a['hm'],
                files=' + '.join(c['fname'] for c in a['channels']),
                mass=mass, mass_tag=a['defaults'].get('mass_tag', ''),
                mass_from_file=a['defaults'].get('mass_from_file', False),
                time=time, vhs=vhs, vinj=vinj, by_product=by,
                peaks=[dict(name=p['name'], src=p.get('src', ''), rt=round(p['rt'], 4),
                            drt=p.get('drt', ''), channel=p['channel'], fname='',
                            area_file=round(p['area_file'], 6),
                            area_disp=round(p['area_disp'], 3),
                            height=round(p['height'], 5), pct=round(p['pct'], 3))
                       for p in a['peaks']])


def batch_rows(root, params=None, only_paths=None):
    params = params or {}
    calib = load_calib()
    coef = float(params.get('coef', AREA_COEF))
    tol = float(params.get('tol', RT_TOL))
    min_area = float(params.get('min_area', MIN_AREA))
    rows = scan(root)
    groups = {}
    for r in rows:
        groups.setdefault(r['key'], []).append(r)
    if only_paths:
        want = {os.path.normcase(os.path.abspath(p)) for p in only_paths}
        groups = {k: g for k, g in groups.items()
                  if any(os.path.normcase(os.path.abspath(x['path'])) in want for x in g)}
    out, skipped = [], []
    for key, g in groups.items():
        g = sorted(g, key=lambda r: (r['family'] != 'FID', r['fname']))
        main = g[0]
        try:
            a = build_analysis(main['path'], coef, tol, min_area, calib,
                               rows=rows, with_trace=False)
        except Exception as e:
            skipped.append((main['fname'], f'{type(e).__name__}: {e}'))
            continue
        r = row_from_analysis(a, params)
        for pk in r['peaks']:
            pk['fname'] = main['fname']
        if not r['by_product']:
            skipped.append((r['files'], '没有可用峰'))
            continue
        out.append(r)
    return out, skipped


# ---------------- 导出 ----------------
BASE_COLS = ['样品名', '文件', '进样时间', '催化剂量/mg', '催化剂量来源', '反应时间/h',
             '顶空体积/mL', '进样体积/mL']
METRICS = [('选择性/%', 'sel'), ('碳选择性/%', 'selC'), ('电子选择性/%', 'selE'),
           ('产量/(μmol/g)', 'umol_g'), ('产率/(μmol/(g·h))', 'rate')]
LONG_HEAD = ['sample', 'file', 'inject_time', 'product', 'area_fA_s', 'yield_umol_per_g',
             'rate_umol_per_g_h', 'selectivity_pct', 'c_selectivity_pct',
             'e_selectivity_pct', 'catalyst_mg', 'reaction_time_h', 'headspace_mL',
             'injection_mL', 'catalyst_mass_source']


def _hhmm(s):
    s = re.sub(r'\D', '', str(s or ''))
    return f'{s[:2]}:{s[2:4]}' if len(s) >= 4 else (s or '')


def _safe_name(n):
    n = re.sub(r'[^A-Za-z0-9._-]+', '_', str(n or '')).strip('._')
    return n[:80] or 'gc9790_export'


def _num(v, nd=6):
    if v is None:
        return ''
    return round(v, nd) if isinstance(v, float) else v


def _wide(rows, prods):
    """宽表：一行一个样品；产物名做上层表头（合并单元格），指标做下层，不再重复写 5 遍"""
    g1 = ['样品信息'] + [''] * (len(BASE_COLS) - 1)
    g2 = list(BASE_COLS)
    for p in prods:
        g1 += [p] + [''] * (len(METRICS) - 1)
        g2 += [m for m, _ in METRICS]
    out = []
    for r in rows:
        line = [r.get('sample', ''), r.get('files', ''), _hhmm(r.get('hm')),
                (round(r['mass'] * 1000, 4) if r.get('mass') else ''),
                ('文件名 ' + r.get('mass_tag', '')) if r.get('mass_from_file') else '未读到',
                r.get('time', ''), r.get('vhs', ''), r.get('vinj', '')]
        for p in prods:
            d = (r.get('by_product') or {}).get(p) or {}
            line += [_num(d.get(k)) for _, k in METRICS]
        out.append(line)
    return g1, g2, out


def _long(rows, prods):
    """长表（tidy）：一行 = 一个样品的一个产物；列名英文、数值全数字，pandas/R/Origin 直接读"""
    out = []
    for r in rows:
        for p in prods:
            d = (r.get('by_product') or {}).get(p)
            if not d:
                continue
            out.append([r.get('sample', ''), r.get('files', ''), _hhmm(r.get('hm')), p,
                        _num(d.get('area')), _num(d.get('umol_g')), _num(d.get('rate')),
                        _num(d.get('sel')), _num(d.get('selC')), _num(d.get('selE')),
                        (round(r['mass'] * 1000, 4) if r.get('mass') else ''),
                        r.get('time', ''), r.get('vhs', ''), r.get('vinj', ''),
                        ('file:' + r.get('mass_tag', '')) if r.get('mass_from_file') else 'default'])
    return LONG_HEAD, out


def export_bytes(body):
    """返回 (字节, 文件名, Content-Type)：只在内存里生成，不落盘、不留存档"""
    rows = body.get('rows', [])
    prods = body.get('products') or PRODUCT_FALLBACK
    params = body.get('params', {})
    fmt = (body.get('format') or 'xlsx').lower()
    name = _safe_name(body.get('name'))
    lhead, llines = _long(rows, prods)

    if fmt == 'csv':
        import csv
        import io
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(lhead)
        w.writerows(llines)
        return buf.getvalue().encode('utf-8-sig'), name + '.csv', 'text/csv; charset=utf-8'

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    import io
    head_font = Font(bold=True)
    head_fill = PatternFill('solid', fgColor='EAF1F8')
    ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)

    wb = Workbook()

    # 1) 汇总：宽表，两层表头
    g1, g2, wlines = _wide(rows, prods)
    ws = wb.active
    ws.title = '汇总'
    ws.append(g1)
    ws.append(g2)
    for ln in wlines:
        ws.append(ln)
    ncol = len(BASE_COLS) + len(prods) * len(METRICS)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(BASE_COLS))
    col = len(BASE_COLS) + 1
    for _p in prods:
        ws.merge_cells(start_row=1, start_column=col, end_row=1,
                       end_column=col + len(METRICS) - 1)
        col += len(METRICS)
    for rr in (1, 2):
        for c in range(1, ncol + 1):
            cell = ws.cell(rr, c)
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = ctr
    for i in range(1, ncol + 1):
        ws.column_dimensions[get_column_letter(i)].width = (
            34 if i in (1, 2) else (14 if i <= len(BASE_COLS) else 11))
    ws.freeze_panes = 'C3'

    # 2) 数据：长表，给别的软件/脚本读
    ws2 = wb.create_sheet('数据')
    ws2.append(lhead)
    for c in ws2[1]:
        c.font = head_font
        c.fill = head_fill
    for ln in llines:
        ws2.append(ln)
    for i, wd in enumerate([34, 40, 12, 10, 11, 16, 18, 14, 16, 16, 12, 14, 14, 12, 20], 1):
        ws2.column_dimensions[get_column_letter(i)].width = wd
    ws2.freeze_panes = 'A2'
    ws2.auto_filter.ref = 'A1:%s%d' % (get_column_letter(len(lhead)), ws2.max_row)

    # 3) 峰明细
    ws3 = wb.create_sheet('峰明细')
    ws3.append(['样品名', '通道', '文件', '产物', '来源', 'RT/min', 'RT偏差/min',
                '面积(文件 mV·s)', '面积(fA·s)', '峰高/mV', '面积%'])
    for c in ws3[1]:
        c.font = head_font
        c.fill = head_fill
    for r in rows:
        for pk in r.get('peaks', []):
            ws3.append([r.get('sample', ''), pk.get('channel', ''), pk.get('fname', ''),
                        pk.get('name', ''), pk.get('src', ''), pk.get('rt', ''),
                        pk.get('drt', ''), pk.get('area_file', ''), pk.get('area_disp', ''),
                        pk.get('height', ''), pk.get('pct', '')])
    for i, wd in enumerate([34, 8, 40, 10, 16, 10, 12, 16, 16, 10, 9], 1):
        ws3.column_dimensions[get_column_letter(i)].width = wd
    ws3.freeze_panes = 'A2'

    # 4) 参数
    ws4 = wb.create_sheet('参数')
    ws4.append(['项', '值'])
    for c in ws4[1]:
        c.font = head_font
        c.fill = head_fill
    for k, v in params.items():
        ws4.append([k, v])
    ws4.column_dimensions['A'].width = 30
    ws4.column_dimensions['B'].width = 70
    bio = io.BytesIO()
    wb.save(bio)
    return (bio.getvalue(), name + '.xlsx',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


# ---------------- HTTP ----------------
folder_lock = threading.Lock()


def enable_picker_dpi():
    """在独立选目录进程创建首个窗口前启用逐显示器 DPI 感知。"""
    if sys.platform != 'win32':
        return
    import ctypes

    user32 = ctypes.windll.user32
    try:
        if user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4)):  # Per Monitor V2
            return
    except AttributeError:
        pass
    try:
        if ctypes.windll.shcore.SetProcessDpiAwareness(2) == 0:
            return
    except (AttributeError, OSError):
        pass
    user32.SetProcessDPIAware()


def choose_folder(initial):
    enable_picker_dpi()
    import tkinter as tk
    from tkinter import filedialog

    window = tk.Tk()
    try:
        window.withdraw()
        window.attributes('-topmost', True)
        options = {}
        if initial and os.path.isdir(initial):
            options['initialdir'] = os.path.abspath(initial)
        return filedialog.askdirectory(parent=window, title='选择 GC 数据文件夹',
                                       mustexist=True, **options)
    finally:
        window.destroy()


class Handler(BaseHTTPRequestHandler):
    def log_message(self, *a):
        pass

    def _send(self, code, data, ctype='application/json; charset=utf-8'):
        if isinstance(data, (dict, list)):
            data = json.dumps(data, ensure_ascii=False)
        if isinstance(data, str):
            data = data.encode('utf-8')
        self.send_response(code)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(data)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(data)

    def _page(self, filename):
        with open(os.path.join(APP_RES, filename), 'rb') as f:
            html = f.read()
        if hasattr(self.server, 'pages'):
            with open(os.path.join(APP_RES, 'lifetime.js'), 'rb') as script:
                html = html.replace(b'</head>', b'<script>' + script.read() + b'</script></head>', 1)
        return self._send(200, html, 'text/html; charset=utf-8')

    def do_GET(self):
        try:
            u = urlparse(self.path)
            q = parse_qs(u.query)
            if u.path == '/api/page' and hasattr(self.server, 'pages'):
                if self.headers.get('Accept') != 'text/event-stream':
                    return self._send(400, {})
                self.send_response(200)
                self.send_header('Content-Type', 'text/event-stream')
                self.send_header('Cache-Control', 'no-store')
                self.end_headers()
                self.server.pages.update(1)
                try:
                    while True:
                        self.wfile.write(b': connected\n\n')
                        time.sleep(1)
                except OSError:
                    pass
                finally:
                    self.server.pages.update(-1)
                return
            if u.path in ('/', '/index.html'):
                return self._page('ui.html')
            if u.path in ('/calc', '/calc.html'):
                return self._page('calc.html')
            if u.path in ('/tcd', '/tcd.html'):
                m = (q.get('m', [''])[0] or '').lower()
                if m not in ('air', 'none', 'calc'):
                    m = load_tcd_file().get('last_mode') or 'air'
                page = 'calc.html' if m == 'calc' else 'tcd.html'
                return self._page(page)
            if u.path == '/api/tcd_file':
                cfg = load_tcd_file()
                cfg['ok'] = True
                cfg['modes'] = [dict(id=m, label=l) for m, l in TCD_FILE_MODES]
                cfg['dir_default'] = cfg.get('dir') or DEFAULT_ROOT
                return self._send(200, cfg)
            if u.path == '/api/tcd_file/scan':
                d = q.get('dir', [''])[0] or load_tcd_file().get('dir') or DEFAULT_ROOT
                t = tcd_tree(d)
                t['dir'] = d
                return self._send(200, t)
            if u.path == '/api/tcd_calc':
                return self._send(200, dict(ok=True, config=load_tcd_calc()))
            if u.path.startswith('/docs/'):
                name = unquote(u.path[len('/docs/'):]).replace('..', '').strip()
                fp = os.path.join(DOCS_DIR, name)
                if name and os.path.isfile(fp):
                    with open(fp, 'rb') as f:
                        return self._send(200, f.read(), 'text/plain; charset=utf-8')
                return self._send(404, dict(error='doc not found'))
            if u.path == '/api/calib':
                d = dict(load_calib())
                d['root_default'] = DEFAULT_ROOT
                return self._send(200, d)
            if u.path == '/api/files':
                root = q.get('root', [DEFAULT_ROOT])[0] or DEFAULT_ROOT
                remember_root(root)
                return self._send(200, dict(root=root, files=scan(root)))
            if u.path == '/api/tree':
                root = q.get('root', [DEFAULT_ROOT])[0] or DEFAULT_ROOT
                remember_root(root)
                return self._send(200, tree(root))
            if u.path == '/api/analysis':
                p = unquote(q.get('path', [''])[0])
                return self._send(200, build_analysis(
                    p, coef=float(q.get('coef', [AREA_COEF])[0]),
                    tol=float(q.get('tol', [RT_TOL])[0]),
                    min_area=float(q.get('min_area', [MIN_AREA])[0]),
                    profile=(q.get('profile', [''])[0] or None)))
            return self._send(404, dict(error='not found'))
        except Exception as e:
            _log_exc()
            return self._send(500, dict(error=f'{type(e).__name__}: {e}'))

    def do_POST(self):
        try:
            u = urlparse(self.path)
            ln = int(self.headers.get('Content-Length', 0))
            body = json.loads(self.rfile.read(ln).decode('utf-8') or '{}')
            if u.path == '/api/choose-folder':
                origin = 'http://127.0.0.1:%d' % self.server.server_port
                if self.headers.get('Origin') != origin or self.headers.get('X-GC-Folder') != '1':
                    return self._send(403, dict(error='请从本机换算器打开'))
                if not folder_lock.acquire(blocking=False):
                    return self._send(409, dict(error='已有文件夹选择窗口打开'))
                try:
                    command = [sys.executable]
                    if not getattr(sys, 'frozen', False):
                        command.append(os.path.join(APP_RES, 'main.py'))
                    result = subprocess.run(
                        command + ['--choose-folder', body.get('initial') or ''],
                        capture_output=True, check=True, creationflags=subprocess.CREATE_NO_WINDOW)
                    path = json.loads(result.stdout)
                except Exception as exc:
                    return self._send(500, dict(error='打开文件夹窗口失败，' + str(exc)))
                finally:
                    folder_lock.release()
                return self._send(200, dict(path=os.path.normpath(path) if path else ''))
            if u.path == '/api/resolve':
                names = [os.path.basename(n) for n in body.get('names', [])]
                root = body.get('root') or DEFAULT_ROOT
                rows = scan(root)
                hit = []
                for n in names:
                    m = next((r for r in rows if r['fname'].lower() == n.lower()), None)
                    if m:
                        hit.append(m)
                return self._send(200, dict(files=hit, missing=[n for n in names
                                                                if not any(h['fname'].lower() == n.lower() for h in hit)]))
            if u.path == '/api/import_calib':
                global _CAL
                txt = body.get('text') or ''
                if isinstance(body.get('json'), dict):
                    data = body['json']
                else:
                    t = re.sub(r'^\s*```[a-zA-Z]*\s*|\s*```\s*$', '', str(txt)).strip()
                    try:
                        data = json.loads(t)
                    except Exception as e:
                        return self._send(400, dict(error='JSON 解析失败：%s' % e))
                if not isinstance(data, dict) or not isinstance(data.get('K'), dict) or not data['K']:
                    return self._send(400, dict(error='JSON 里缺少 K 对象（形如 "K": {"CH4": 1.4e8, ...}）'))
                K = {}
                for kk, vv in data['K'].items():
                    try:
                        val = float(vv)
                    except Exception:
                        continue
                    if val > 0 and str(kk).strip().upper() in PRODUCT_FALLBACK:
                        K[str(kk).strip().upper()] = val
                if not K:
                    return self._send(400, dict(error='K 里没有可用的数值（需为大于 0 的数）'))
                data['K'] = K
                data.setdefault('products', [p for p in PRODUCT_FALLBACK if p in K])
                data.setdefault('profiles', {
                    '2mg': dict(name='2 mg 催化剂量', mass_g=0.002),
                    '5mg': dict(name='5 mg 催化剂量', mass_g=0.005)})
                data.setdefault('default', '2mg')
                data.setdefault('vinj', 0.1)
                data.setdefault('vhs', 67.0)
                try:
                    os.makedirs(os.path.dirname(CAL_JSON), exist_ok=True)
                    with open(CAL_JSON, 'w', encoding='utf-8') as f:
                        json.dump(data, f, ensure_ascii=False, indent=2)
                except Exception as e:
                    return self._send(500, dict(error='写入失败：%s' % e))
                _CAL = None
                return self._send(200, load_calib())
            if u.path == '/api/tcd_calc':
                return self._send(200, dict(ok=True, config=save_tcd_calc(body.get('config') or body)))
            if u.path == '/api/tcd_file':
                return self._send(200, dict(ok=True, config=save_tcd_file(body.get('config') or body)))
            if u.path == '/api/tcd_file/air':
                cfg = _merge_tcd_file(load_tcd_file(), body.get('config') or {})
                ref = tcd_air_read(body.get('path') or '', cfg)
                cfg['air'] = ref
                cfg = save_tcd_file(cfg)
                return self._send(200, dict(ok=True, air=ref, config=cfg))
            if u.path == '/api/tcd_file/calc':
                cfg = _merge_tcd_file(load_tcd_file(), body.get('config') or {})
                rows = []
                for p in [x for x in (body.get('paths') or []) if x][:500]:
                    try:
                        rows.append(tcd_file_row(p, cfg))
                    except Exception as e:
                        rows.append(dict(path=p, fname=os.path.basename(str(p)),
                                         error='%s: %s' % (type(e).__name__, e)))
                return self._send(200, dict(rows=rows, count=len(rows), config=cfg))
            if u.path == '/api/tcd_file/export':
                cfg = _merge_tcd_file(load_tcd_file(), body.get('config') or {})
                rows = []
                for p in [x for x in (body.get('paths') or []) if x][:500]:
                    try:
                        rows.append(tcd_file_row(p, cfg))
                    except Exception:
                        continue
                data, fn, ctype = tcd_export_bytes(rows, cfg)
                self.send_response(200)
                self.send_header('Content-Type', ctype)
                self.send_header('Content-Disposition', 'attachment; filename="%s"' % fn)
                self.send_header('Content-Length', str(len(data)))
                self.send_header('Cache-Control', 'no-store')
                self.end_headers()
                self.wfile.write(data)
                return
            if u.path == '/api/calib':
                return self._send(200, save_calib(body))
            if u.path == '/api/batch':
                root = body.get('root') or DEFAULT_ROOT
                remember_root(root)
                rows, skipped = batch_rows(root,
                                           body.get('params') or {},
                                           body.get('paths') or None)
                return self._send(200, dict(rows=rows, skipped=skipped,
                                            count=len(rows)))
            if u.path == '/api/export':
                data, fn, ctype = export_bytes(body)
                self.send_response(200)
                self.send_header('Content-Type', ctype)
                self.send_header('Content-Disposition', 'attachment; filename="%s"' % fn)
                self.send_header('Content-Length', str(len(data)))
                self.send_header('Cache-Control', 'no-store')
                self.end_headers()
                self.wfile.write(data)
                return
            if u.path == '/api/show':
                p = body.get('path', '')
                if p and os.path.exists(p):
                    subprocess.Popen(['explorer', os.path.normpath(p if os.path.isdir(p) else os.path.dirname(p))])
                return self._send(200, dict(ok=True))
            return self._send(404, dict(error='not found'))
        except Exception as e:
            _log_exc()
            return self._send(500, dict(error=f'{type(e).__name__}: {e}'))


def _port_busy(p):
    """端口上是否已经有程序在监听。

    Windows 上 SO_REUSEADDR 允许两个进程绑同一个端口（会互相抢连接），
    所以不能只靠 bind 是否抛 OSError 判断「端口被占」。
    """
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(0.25)
    try:
        return s.connect_ex(('127.0.0.1', p)) == 0
    finally:
        s.close()


def make_server(preferred=PORT, tries=12):
    """从 preferred 开始找空闲端口（被占就 +1）"""
    for p in range(preferred, preferred + tries):
        if _port_busy(p):
            continue
        try:
            return ThreadingHTTPServer(('127.0.0.1', p), Handler), p
        except OSError:
            continue
    raise SystemExit(f'端口 {preferred}–{preferred + tries - 1} 都被占用')


def main():
    import desktop
    desktop.run()


if __name__ == '__main__':
    main()
