"""Add chart properties to an existing model.json without re-extracting the workbook.
Usage: python3 tools/patch_charts.py workbook.xlsx app/model.json"""
import json, sys, zipfile
import xml.etree.ElementTree as ET
sys.path.insert(0, __import__('os').path.dirname(__file__))
from chartprops import chart_props

zf = zipfile.ZipFile(sys.argv[1])
model = json.load(open(sys.argv[2], encoding='utf-8'))
parts = sorted([n for n in zf.namelist() if n.startswith('xl/charts/chart') and n.endswith('.xml')])
charts = [(si, d) for si, s in enumerate(model['sheets']) for d in s.get('drawings', []) if d.get('kind') == 'chart']
assert len(parts) == len(charts) == 2, (parts, len(charts))
for (si, d), part in zip(charts, parts):
    cx = ET.fromstring(zf.read(part))
    d['chart']['props'] = chart_props(cx)
    print(model['sheets'][si]['name'], part, json.dumps(d['chart']['props'], ensure_ascii=False)[:300])
json.dump(model, open(sys.argv[2], 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
