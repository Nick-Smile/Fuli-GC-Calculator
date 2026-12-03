# -*- coding: utf-8 -*-
"""全量导出：扫一遍数据根目录，把所有 .src 里的软件积分峰导成一张总表。
用法：python -X utf8 scripts\\export_all.py [--root 目录] [--out 文件名.xlsx]
"""
import argparse
import glob
import json
import os
import sys
import time
from collections import OrderedDict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gc_src

def _default_root():
    """数据根目录：优先 设置.json 里的 root，其次命令行 --root"""
    cfg = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '设置.json')
    try:
        with open(cfg, encoding='utf-8') as f:
            return (json.load(f) or {}).get('root') or ''
    except Exception:
        return ''


DEFAULT_ROOT = _default_root()
PROJ = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT_DIR = os.path.join(PROJ, 'output')

COMPS = ['H2', 'CH4', 'CO', 'C2H4', 'C2H6', 'C2H2']
# K 从 data/calibration.json 读（由用户按 docs/标准曲线导入须知.md 生成）
def _load_K():
    cfgp = os.path.join(PROJ, 'data', 'calibration.json')
    try:
        with open(cfgp, encoding='utf-8') as f:
            return {k: float(v) for k, v in (json.load(f).get('K') or {}).items()}
    except Exception:
        return {}

K = _load_K()
UNIT = 10000.0       # 文件面积(mV·s) -> 旧计算表口径面积（用 CH4 校验：误差<3%）
VHS, VINJ = 67.0, 0.1


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--root', default=DEFAULT_ROOT)
    ap.add_argument('--out', default=None)
    args = ap.parse_args()

    files = sorted(glob.glob(os.path.join(args.root, '**', '*.src'), recursive=True))
    print(f'共 {len(files)} 个 .src，开始解析…')
    t0 = time.time()
    rows = []            # 明细
    wide = OrderedDict()  # 汇总：样品 -> {组分: 面积 μV·s}
    nores = []
    for i, F in enumerate(files, 1):
        if i % 100 == 0:
            print(f'  {i}/{len(files)}  {time.time()-t0:.0f}s')
        try:
            g = gc_src.load(F, auto=False)
        except Exception as e:
            nores.append((F, f'解析异常 {type(e).__name__}: {e}'))
            continue
        info = g.info
        key = os.path.relpath(os.path.dirname(F), args.root) + '\\' + g.fname
        wide[key] = OrderedDict((c, 0.0) for c in COMPS)
        if not g.has_table:
            nores.append((key, '无积分峰表'))
            continue
        anyarea = False
        for p in g.peaks:
            if p['area'] <= 0:
                continue
            anyarea = True
            uvs = p['area'] * UNIT
            umol = (VHS / VINJ) * uvs / K.get(p['name'], 0) if p['name'] in K else ''
            rows.append([key, info['channel'], info['sample'], info['date'], info['hm'],
                         p['name'] or '(未命名)', round(p['rt'], 4), round(p['area'], 6),
                         round(uvs, 3), round(p['height'], 6), round(p['width'], 5),
                         round(p['pct'], 3), round(p['start'] * g.dt / 60, 3),
                         round(p['end'] * g.dt / 60, 3),
                         round(umol, 8) if umol != '' else ''])
            if p['name'] in wide[key]:
                wide[key][p['name']] += uvs
        if not anyarea:
            nores.append((key, '峰表面积全为 0'))

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    os.makedirs(OUT_DIR, exist_ok=True)
    out = args.out or os.path.join(OUT_DIR, 'GC峰表面积汇总_全部文件.xlsx')
    wb = Workbook()

    ws = wb.active
    ws.title = '明细'
    head = ['文件', '通道', '样品', '月日', '时分', '组分', '保留时间/min',
            '面积/(mV·s)', '面积/(μV·s)', '峰高/mV', '峰宽/min', '面积%',
            '起点/min', '终点/min', 'μmol（旧K占位）']
    ws.append(head)
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(horizontal='center')
    for r in rows:
        ws.append(r)
    for col, w in zip('ABCDEFGHIJKLMNO',
                      [52, 8, 40, 7, 7, 10, 13, 13, 13, 11, 11, 10, 11, 11, 16]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = 'A2'

    ws2 = wb.create_sheet('面积汇总(μV·s)')
    ws2.append(['文件'] + COMPS + ['合计'])
    for c in ws2[1]:
        c.font = Font(bold=True)
    for k, d in wide.items():
        ws2.append([k] + [round(d[c], 3) for c in COMPS] + [round(sum(d.values()), 3)])
    ws2.column_dimensions['A'].width = 60
    for col in 'BCDEFGH':
        ws2.column_dimensions[col].width = 12
    ws2.freeze_panes = 'B2'

    ws3 = wb.create_sheet('无积分结果的文件')
    ws3.append(['文件', '原因'])
    for c in ws3[1]:
        c.font = Font(bold=True)
    for k, why in nores:
        ws3.append([k, why])
    ws3.column_dimensions['A'].width = 62
    ws3.column_dimensions['B'].width = 26

    ws4 = wb.create_sheet('说明')
    ws4.append(['项', '值'])
    ws4.append(['数据根目录', args.root])
    ws4.append(['文件数', len(files)])
    ws4.append(['有峰的峰记录', len(rows)])
    ws4.append(['无积分结果的文件', len(nores)])
    ws4.append(['面积单位换算', '文件内面积单位 mV·s，本表 ×1000 转成 μV·s'])
    ws4.append(['换算公式', 'μmol = (V顶空/V进样) × 面积(μV·s) / K；再 ÷催化剂质量(g)、÷时间(h)'])
    ws4.append(['V顶空/mL', VHS])
    ws4.append(['V进样/mL', VINJ])
    for c, k in K.items():
        ws4.append([f'K_{c}（旧表占位）', k])
    ws4.column_dimensions['A'].width = 26
    ws4.column_dimensions['B'].width = 78
    wb.save(out)
    print(f'\n完成：{len(rows)} 条峰记录，{len(nores)} 个文件无结果，用时 {time.time()-t0:.0f}s')
    print('已写出：', out)
    return out


if __name__ == '__main__':
    main()