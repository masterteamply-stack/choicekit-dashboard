#!/usr/bin/env python3
"""MENA 섹션 아래 Chinese Vehicle Promotion 품번 상세 (const CNMENA).

  python3 scripts/sync_cn_mena_sku.py          # HTML 의 const CNORD + cn_bom_list.csv 로 다시 만듦
  python3 scripts/sync_cn_mena_sku.py --check  # 쓰지 않고 합계만

CNORD 의 MENA 권역 · 5월~ 금액을 품번별로 모으고, 차종은 cn_bom_list.csv 에서 붙임.
합계가 CNP 의 MENA cn26 / cn26_sku 와 같아야 함 — 다르면 멈춤.
CNORD 에는 수량 · 고객 칸이 없어 여기서도 금액만 셈.
"""
import csv, json, os, re, sys, collections

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
BOM = os.path.join(ROOT, 'cn_bom_list.csv')
RG, FROM, START = 'MENA', '05', '11'        # 5월 오더부터 집계 · 11월 콘텐츠 배포(2026-12-11 통일)
PART = {'CSL': 'STABILIZER LINK', 'CBJ': 'BALL JOINT', 'ROT': 'OUTER TIE ROD',
        'RIT': 'INNER TIE ROD', 'CLC': 'CONTROL ARM', 'CBH': 'BUSH'}


def const(s, name):
    i = s.index('const %s=' % name) + len('const %s=' % name) if ('const %s=' % name) in s \
        else s.index('const %s =' % name) + len('const %s =' % name)
    return json.JSONDecoder().raw_decode(s[i:].lstrip())[0]


s = open(HTML, encoding='utf-8').read()
O, P = const(s, 'CNORD'), const(s, 'CNP')
mdl = collections.defaultdict(list)
for r in csv.DictReader(open(BOM, encoding='utf-8-sig')):
    b, md = r['brand'].strip(), r['model'].strip()
    m = md if md.upper().startswith(b.upper()) else ('%s %s' % (b, md)).strip()
    if m not in mdl[r['bom']]: mdl[r['bom']].append(m)

ms = [m for m in O['months'] if m >= FROM]
rows = []
for it in O['items']:
    v = it[5].get(RG, {})
    tot = sum(v.get(m, 0) for m in ms)
    if tot <= 0: continue
    rows.append({'sku': it[0], 'brand': it[3], 'only': it[4] == 'ONLY',
                 'part': PART.get(re.match(r'[A-Z]+', it[0]).group(0), ''),
                 'model': ' / '.join(mdl.get(it[0], [])),
                 'pre': round(sum(v.get(m, 0) for m in ms if m < START), 2),
                 'post': round(sum(v.get(m, 0) for m in ms if m >= START), 2),
                 'm': {m: round(v[m], 2) for m in ms if v.get(m)},
                 'tot': round(tot, 2)})
rows.sort(key=lambda r: -r['tot'])
ref = next(r for r in P['rows'] if r['region'] == RG)
tot = round(sum(r['tot'] for r in rows), 2)
print('MENA %d종 $%s (CNP %d종 $%s)' % (len(rows), f'{tot:,.2f}', ref['cn26_sku'], f"{ref['cn26']:,.2f}"))
if len(rows) != ref['cn26_sku'] or abs(tot - ref['cn26']) > 0.05:
    sys.exit('CNP 와 합계가 다름 — 원장이 서로 다른 파일임')
if '--check' in sys.argv: sys.exit(0)
out = {'region': RG, 'months': ms, 'start': START, 'cut': ref['cut'], 'tot': tot, 'n': len(rows),
       'q': ref['cn26_q'], 'cust': ref['cn26_cust'], 'rows': rows}
blk = '<script>const CNMENA = ' + json.dumps(out, ensure_ascii=False, separators=(',', ':')) + ';</script>'
pat = re.compile(r'<script>const CNMENA = .*?;</script>', re.S)
if pat.search(s): s = pat.sub(lambda _: blk, s, count=1)
else:
    i = s.index('<script>const PLSO =')
    s = s[:i] + blk + '\n' + s[i:]
open(HTML, 'w', encoding='utf-8').write(s)
print('const CNMENA 갱신')
