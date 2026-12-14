#!/usr/bin/env python3
"""고객사별 캠페인 대상 SKU 수(전년/당해/신규)와 MENA Portfolio Expansion SA·BP 품번 표를
오더 마스터 CSV(B 기준: KV 중복=중복없음, 법인 셀인오더·내부거래 제외)에서 집계해 cust_newsku.json 으로 씀.
  python3 scripts/sync_cust_newsku.py --csv-dir /tmp/om --html promo_dashboard_v10_6.html
HTML 의 const D(cust_delta: 고객 코드·프로그램)와 campaign_target_skus.json(프로그램별 대상 SKU)을 읽음.
match_by == 'sku' 프로그램은 대상 SKU 안에서, 'customer' 프로그램은 그 고객의 전 품번에서 셈.
신규 SKU = 당해(2026) 오더가 있고 전년(2025) 오더가 없는 CTR Code 수."""
import argparse, csv, json, re, collections, pathlib

ap = argparse.ArgumentParser()
ap.add_argument('--csv-dir', required=True)
ap.add_argument('--html', default='promo_dashboard_v10_6.html')
ap.add_argument('--targets', default='campaign_target_skus.json')
ap.add_argument('--out', default='cust_newsku.json')
ap.add_argument('--cur', type=int, default=2026)
a = ap.parse_args()
PRV = a.cur - 1

html = open(a.html, encoding='utf-8').read()
D = json.loads(re.search(r'const D\s*=\s*(\{.*?\});?\s*</script>', html, re.S).group(1))
T = json.load(open(a.targets, encoding='utf-8'))
pairs = {}  # (code, program) -> name
for r in D['cust_delta']:
    if r.get('code'):
        pairs[(str(r['code']), r['program'])] = r['name']
codes = {c for c, _ in pairs}
tset = {p: set(v.get('target_skus') or []) for p, v in T.items()}
mode = {p: v.get('match_by', 'sku') for p, v in T.items()}

def norm_variants(code):
    """마스터 CTR Code 와 대상 SKU 표기 차이: 끝의 0C, 앞의 I→C"""
    out = [code]
    if code.endswith('0C'): out.append(code[:-2])
    if code.startswith('I'): out.append('C' + code[1:])
    return out

def ok(r):
    """B 기준: 법인 셀인오더·내부거래 제외('고객 직거래 (America 셀인과 같은 오더)' 는 남김)"""
    if r['KV 중복'] != '중복없음': return False
    t = r['거래 유형']
    return not ('내부거래' in t or t.strip() == '법인 셀인오더')

# 캠페인 기간(start~cut, 전년은 같은 날짜 구간) — const D.campaigns 의 프로그램·권역별 구간
win = {}
for c in D.get('campaigns', []):
    if c.get('start') and (c.get('cut') or c.get('obs_end')):
        win.setdefault(c['program'], (c['start'][5:], (c.get('cut') or c['obs_end'])[5:]))
def in_win(prog, d):
    w = win.get(prog)
    if not w or not d: return True
    md = d[5:10]
    return w[0] <= md <= w[1]

# per customer per CTR code: amounts by year
lines = collections.defaultdict(list)  # (cust, code) -> [(date, year, usd, qty, month)]
for y in (PRV, a.cur):
    for r in csv.DictReader(open(pathlib.Path(a.csv_dir) / f'master_{y}.csv', encoding='utf-8')):
        if r['판매처'] not in codes or not ok(r): continue
        lines[(r['판매처'], r['CTR Code'])].append((r['생성일'], y, float(r['정가(USD)'] or 0), int(float(r['오더 수량'] or 0)), int(r['월'])))

def fold(prog=None):
    """(cust, code) -> 기간 안 합계. prog 가 있으면 그 캠페인 기간으로 자름"""
    out = {}
    for k, ls in lines.items():
        v = {'a25': 0.0, 'a26': 0.0, 'q25': 0, 'q26': 0, 'm': set()}
        for d, y, usd, q, m in ls:
            if prog and not in_win(prog, d): continue
            if y == a.cur:
                v['a26'] += usd; v['q26'] += q; v['m'].add(m)
            else:
                v['a25'] += usd; v['q25'] += q
        out[k] = v
    return out
sku = fold()

def in_target(code, prog):
    if mode.get(prog) != 'sku': return True
    ts = tset.get(prog, set())
    return any(v in ts for v in norm_variants(code))

out = {'cur': a.cur, 'custs': {}}
for (c, prog), name in pairs.items():
    n25 = n26 = new = 0; a25 = a26 = 0.0
    for (cc, code), v in fold(prog).items():
        if cc != c or not in_target(code, prog): continue
        if v['a25'] > 0: n25 += 1
        if v['a26'] > 0:
            n26 += 1
            if v['a25'] <= 0: new += 1
        a25 += v['a25']; a26 += v['a26']
    o = out['custs'].setdefault(c, {'name': name, 'pg': {}})
    o['pg'][prog] = {'n25': n25, 'n26': n26, 'new': new, 'a25': round(a25, 2), 'a26': round(a26, 2)}

# 고객 합계(프로그램 합집합): 같은 SKU 를 두 프로그램이 같이 겨냥해도 한 번만 셈
for c, o in out['custs'].items():
    progs = list(o['pg'])
    n25 = n26 = new = 0
    fp = {p: fold(p) for p in progs}
    for (cc, code) in lines:
        if cc != c or not any(in_target(code, p) for p in progs): continue
        v = {'a25': 0.0, 'a26': 0.0}
        for p in progs:
            if in_target(code, p):
                w = fp[p][(cc, code)]; v['a25'] = max(v['a25'], w['a25']); v['a26'] = max(v['a26'], w['a26'])
        if v['a25'] > 0: n25 += 1
        if v['a26'] > 0:
            n26 += 1
            if v['a25'] <= 0: new += 1
    o['all'] = {'n25': n25, 'n26': n26, 'new': new}

# MENA Portfolio Expansion: SA(GY)·BP(GK) 품번 표
pe = 'Portfolio Expansion Program'
mena_codes = {c for (c, p) in pairs if p == pe}
rows = collections.defaultdict(lambda: {'a25': 0.0, 'a26': 0.0, 'q25': 0, 'q26': 0, 'm': set(), 'cust': set()})
for (c, code), v in fold(pe).items():
    if c not in mena_codes or not in_target(code, pe): continue
    r = rows[code]
    for k in ('a25', 'a26', 'q25', 'q26'): r[k] += v[k]
    r['m'] |= v['m']
    if v['a25'] > 0 or v['a26'] > 0: r['cust'].add(out['custs'][c]['name'])
app = {}
try:  # orders.csv 의 make_model 을 차종 보조 출처로 (빈 값 많음)
    for r in csv.DictReader(open('orders.csv', encoding='utf-8')):
        if r.get('make_model') and r.get('sku'):
            app.setdefault(r['sku'], r['make_model'].replace('_', ' '))
except FileNotFoundError:
    pass
for s in D.get('camp_sku', []):
    for x in s.get('up', []) + s.get('down', []):
        if x.get('app'): app[x['code']] = x['app']
out['mena_sabp'] = sorted([{
    'k': code, 'p': 'SA' if code.startswith('GY') else 'BP' if code.startswith('GK') else '-',
    'a25': round(v['a25'], 2), 'a26': round(v['a26'], 2), 'q25': v['q25'], 'q26': v['q26'],
    'new': v['a26'] > 0 and v['a25'] <= 0, 'm': sorted(v['m']), 'cust': sorted(v['cust']), 'app': app.get(code, '')}
    for code, v in rows.items() if v['a25'] > 0 or v['a26'] > 0], key=lambda r: -(r['a26'] - r['a25']))
# MENA 고객사 × 제품(SA/BP): 금액·신규 SKU 전환수(당해 오더 있고 전년 없는 품번)
cty = {}
for y in (PRV, a.cur):
    for r in csv.DictReader(open(pathlib.Path(a.csv_dir) / f'master_{y}.csv', encoding='utf-8')):
        if r['판매처'] in mena_codes: cty.setdefault(r['판매처'], r['국가(명)'])
cp = collections.defaultdict(lambda: {'a25': 0.0, 'a26': 0.0, 'q25': 0, 'q26': 0, 'n25': 0, 'n26': 0, 'new': 0})
for (c, code), v in fold(pe).items():
    if c not in mena_codes or not in_target(code, pe): continue
    if v['a25'] <= 0 and v['a26'] <= 0: continue
    prod = 'SA' if code.startswith('GY') else 'BP' if code.startswith('GK') else '-'
    e = cp[(c, prod)]
    for k in ('a25', 'a26', 'q25', 'q26'): e[k] += v[k]
    if v['a25'] > 0: e['n25'] += 1
    if v['a26'] > 0:
        e['n26'] += 1
        if v['a25'] <= 0: e['new'] += 1
out['mena_cust'] = sorted([{'code': c, 'k': out['custs'][c]['name'], 'country': cty.get(c, ''), 'p': prod,
                            **{k: (round(v, 2) if isinstance(v, float) else v) for k, v in e.items()}}
                           for (c, prod), e in cp.items()], key=lambda r: (r['k'], r['p']))
# 고객 합계 큰 순, 같은 고객 안에서는 BP → SA
tot = collections.Counter()
for r in out['mena_cust']: tot[r['k']] += r['a26']
out['mena_cust'].sort(key=lambda r: (-tot[r['k']], r['k'], 0 if r['p'] == 'BP' else 1))
json.dump(out, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
print('custs', len(out['custs']), 'mena rows', len(out['mena_sabp']),
      'mena a25/a26', round(sum(r['a25'] for r in out['mena_sabp'])), round(sum(r['a26'] for r in out['mena_sabp'])))
