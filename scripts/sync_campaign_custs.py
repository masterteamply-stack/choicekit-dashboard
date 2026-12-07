#!/usr/bin/env python3
"""캠페인 대상 고객 목록(D.campaigns[].custs · D.cust_delta)을 캠페인 원장과 맞춤.

  python3 scripts/sync_campaign_custs.py [--check]

왜 생겼나
  custs 는 '대상 고객 N곳'과 권역별 고객 수를 세는 목록인데 손으로 넣은 뒤 갱신이 안 돼,
  원장에 오더가 있는 고객이 빠져 있었다(MENA AL ZAIM · CIS PARDIS GROUP). n_cust 는 맞는데
  목록만 한 곳씩 모자라 권역별 수가 MENA 2 · CIS 15 로 나왔다.

규칙
  1. cust_delta 에 있는 고객은 그 캠페인의 custs 에도 있어야 함.
  2. CIS 두 캠페인은 orders.csv(캠페인 원장)에 오더가 있는 고객을 cust_delta 와 custs 에 올림.
     전년(a25)은 그 고객의 전년 같은 대상 SKU 오더가 없으면 0.
  MENA 는 sync_mena.py 가 cust_delta 를 관리하므로(EURL TASSRIAA 는 거기서 뺌) 1번만 적용.
"""
import collections, csv, json, os, re, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
html = open(HTML, encoding='utf-8', newline='').read()
m = re.search(r'<script>const D = (\{.*?\});</script>', html, re.S)
D = json.loads(m.group(1))
cd = D.setdefault('cust_delta', [])
CTY = {'타지키스탄': 'TAJIKISTAN', '카자흐스탄': 'KAZAKHSTAN', '아제르바이잔': 'AZERBAIJAN', '투르크메니스탄': 'TURKMENISTAN',
       '우즈베키스탄': 'UZBEKISTAN', '키르기스스탄': 'KYRGYZSTAN', '조지아': 'GEORGIA', '아르메니아': 'ARMENIA'}
led = collections.defaultdict(lambda: {'a': 0.0, 'code': '', 'cty': ''})
for r in csv.DictReader(open(os.path.join(ROOT, 'orders.csv'), encoding='utf-8')):
    if r['region'] != 'CIS' or r['promotion_category'] not in ('Asian vehicle', 'European vehicle'): continue
    v = led[(r['promotion_category'], (r['customer'] or '').strip())]
    v['a'] += float(r['amount'] or 0); v['code'] = r.get('Customer_No') or v['code']; v['cty'] = r['country'] or v['cty']
log = []
for (prog, name), v in sorted(led.items()):
    if any(x['region'] == 'CIS' and x['program'] == prog and x['name'] == name for x in cd): continue
    cd.append({'code': str(v['code']), 'name': name, 'country': CTY.get(v['cty'], v['cty']), 'region': 'CIS',
               'program': prog, 'a25': 0.0, 'a26': round(v['a'], 2)})
    log.append(f'cust_delta + CIS · {prog} · {name} ${v["a"]:,.0f}')
for c in D['campaigns']:
    for x in cd:
        if x['region'] == c['region'] and x['program'] == c['program'] and x['name'] not in c.get('custs', []):
            c.setdefault('custs', []).append(x['name']); log.append(f"custs + {c['region']} · {c['program']} · {x['name']}")
print('\n'.join(log) or '변경 없음')
if log and '--check' not in sys.argv:
    out = html[:m.start(1)] + json.dumps(D, ensure_ascii=False, separators=(',', ':')) + html[m.end(1):]
    open(HTML, 'w', encoding='utf-8', newline='').write(out)
