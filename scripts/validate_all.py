# -*- coding: utf-8 -*-
"""在全部 .src 上验证解析器"""
import glob, os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from gc_src import GCSrc

def _default_base():
    if len(sys.argv) > 1:
        return sys.argv[1]
    cfg = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '设置.json')
    try:
        import json
        with open(cfg, encoding='utf-8') as f:
            return (json.load(f) or {}).get('root') or '.'
    except Exception:
        return '.'


BASE = _default_base()
files = sorted(glob.glob(os.path.join(BASE, '**', '*.src'), recursive=True))
print(f'共 {len(files)} 个 .src\n')
bad = 0
for F in files:
    try:
        g = GCSrc(F)
    except Exception as e:
        print(f'!! {os.path.basename(F)} -> {e}')
        bad += 1
        continue
    comps = ','.join(c['name'] for c in g.components) if g.components else 'NO-COMP'
    pk = [(p['name'] or '(未命名)', round(p['rt'], 3), round(p['area'], 4),
           '%.3f' % (p['area'] * 1000), p['start'], p['end']) for p in g.peaks]
    print(f'{g.fname[:58]:<60} n={g.n:6d} dt={g.dt:.4f} 时长={g.run_minutes:5.2f}min '
          f'组件={comps} 峰表@0x{g.peak_table_off if g.peak_table_off else 0:x} k={g.peak_count}')
    for row in pk:
        print(f'     峰 {row}')
print(f'\n失败 {bad} 个')