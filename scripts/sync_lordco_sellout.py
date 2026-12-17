#!/usr/bin/env python3
"""Lordco Sell-out(매장 판매 수량) · 재고 → lordco_data.json 의 sellout 블록.
사용: python3 scripts/sync_lordco_sellout.py <Lordco_L12_QOH_RAWdata.xlsx> [--check]
      그 다음 python3 scripts/sync_lordco.py (대시보드에 반영)
 · 'Sales ' 시트: 품번별 월별 판매 수량(Lordco 매장 → 고객). 금액 열이 없음.
 · 'inventory' 시트: 품번별 UnitCost(USD · Lordco 매입가) · 12M Sales(L열) · QOH.
 · 금액은 수량 × UnitCost 로 환산한 참고값(매입가 기준)이지 Lordco 판매가가 아님."""
import sys, os, json, re, datetime, collections
import openpyxl
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
args = [a for a in sys.argv[1:] if not a.startswith('--')]
if not args: sys.exit(__doc__)
wb = openpyxl.load_workbook(args[0], data_only=True, read_only=True)
S = list(next(w for w in wb if w.title.strip().lower() == 'sales').iter_rows(values_only=True))
I = list(wb['inventory'].iter_rows(values_only=True))
H = [str(c).strip() if c is not None else '' for c in I[0]]
ix = lambda n: H.index(n)
inv = {r[ix('Part')]: r for r in I[1:] if r[ix('Part')]}
num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
cost = {p: num(r[ix('UnitCost')]) for p, r in inv.items()}

mcols = [(j, c) for j, c in enumerate(S[0]) if isinstance(c, datetime.datetime)]
q = {2025: [None] * 12, 2026: [None] * 12}; v = {2025: [None] * 12, 2026: [None] * 12}
parts = {}; pg = collections.defaultdict(lambda: {2025: [0] * 12, 2026: [0] * 12})
for r in S[2:]:
    line, g, p, st = r[:4]
    if line == 'Total' or not line: continue
    if g == 'Total':                                    # 라인 합계 행 = 월별 수량의 기준
        for j, c in mcols: q[c.year][c.month - 1] = int(num(r[j]))
    elif p == 'Total':
        for j, c in mcols: pg[g][c.year][c.month - 1] = int(num(r[j]))
    elif st == 'Total':
        d = parts.setdefault(p, {'g': g, 2025: [0] * 12, 2026: [0] * 12})
        for j, c in mcols: d[c.year][c.month - 1] += int(num(r[j]))
for y in (2025, 2026):
    for m in range(12):
        if q[y][m] is not None: v[y][m] = round(sum(d[y][m] * cost.get(p, 0) for p, d in parts.items()))
flt = next((str(r[0]) for r in S if r[0] and 'Applied filters' in str(r[0])), '')
mm = re.search(r'is before \w+, (\w+) (\d+), (\d{4})', flt)
cut = (datetime.datetime.strptime(' '.join(mm.groups()), '%B %d %Y') - datetime.timedelta(days=1)).strftime('%Y-%m-%d') if mm else ''
first = min(m for m in range(12) if q[2025][m] is not None) + 1      # 2025 첫 판매 달
last = max(m for m in range(12) if q[2026][m] is not None) + 1       # 2026 마지막 달
W = range(first - 1, last)                                           # 두 해에 다 있는 구간
sm = lambda a: sum(x or 0 for i, x in enumerate(a) if i in W)
desc = lambda p: str(inv[p][ix('Desc')] or '').title() if p in inv else ''
top = sorted(parts.items(), key=lambda kv: -sm(kv[1][2026]))[:10]
# 차종(브랜드)별 판매 — ctr_data(ck_ctr_model)의 CTR 품번 → 대표 적용 차종. 품번당 1개 차종만 있어
# 차종(모델) 단위는 뜻이 약하고 브랜드 단위로 본다. 품번 앞 'CTR' 을 떼고, 없으면 끝의 L/R 을 뗀 품번으로 찾음.
import glob
APP = {}
for f in sorted(glob.glob(os.path.join(ROOT, 'ctr_data', 'chunk_*.json'))):
    for r in json.load(open(f, encoding='utf-8')):
        APP.setdefault(r['ctr_code'], (r.get('brand') or '', r.get('make_model') or ''))
def app(pn):
    c = pn[3:] if pn.startswith('CTR') else pn
    return APP.get(c) or APP.get(c + '0C') or (APP.get(c[:-1]) if c[-1:] in 'LR' else None)
JP = {'TOYOTA', 'HONDA', 'NISSAN', 'MAZDA', 'MITSUBISHI', 'SUBARU', 'ACURA', 'LEXUS', 'SUZUKI', 'INFINITI', 'ISUZU', 'DAIHATSU', 'SCION'}
KR = {'HYUNDAI', 'KIA', 'GENESIS', 'DAEWOO', 'SSANGYONG', 'RENAULT SAMSUNG'}
vb = collections.defaultdict(lambda: [0, 0]); vtyp = collections.Counter()
for p_, d in parts.items():
    b = (app(p_) or ('', ''))[0] or '미확인'
    vb[b][0] += sm(d[2025]); vb[b][1] += sm(d[2026])
for p_, d in parts.items():
    vtyp[desc(p_) or '기타'] += sm(d[2026])
stocked = [r for r in inv.values() if num(r[ix('Free (QTY on Hand)')]) > 0]
out = {
    'src': re.sub(r'^[0-9a-f]{8}-', '', os.path.basename(args[0])),   # 업로드 때 붙는 임시 접두어 제거
    'cut': cut, 'first': first, 'last': last,
    'basis': 'Lordco 매장 판매 수량(Sell-out) · 금액은 수량 × UnitCost(USD · Lordco 매입가) 환산 참고값',
    'q25': q[2025], 'q26': q[2026], 'v25': v[2025], 'v26': v[2026],
    'qcum25': sm(q[2025]), 'qcum26': sm(q[2026]), 'vcum25': sm(v[2025]), 'vcum26': sm(v[2026]),
    'pg': [{'k': g, 'q25': sm(d[2025]), 'q26': sm(d[2026])} for g, d in sorted(pg.items(), key=lambda kv: -sm(kv[1][2026]))],
    'n25': sum(1 for d in parts.values() if sm(d[2025]) > 0), 'n26': sum(1 for d in parts.values() if sm(d[2026]) > 0),
    'top': [{'p': p, 'ctr': str(inv[p][ix('CTR Part #')] or '') if p in inv else '', 'd': desc(p), 'g': d['g'],
             'q25': sm(d[2025]), 'q26': sm(d[2026])} for p, d in top],
    'veh': [{'k': k, 'q25': x[0], 'q26': x[1], 'o': 'JP' if k in JP else 'KR' if k in KR else ''} for k, x in sorted(vb.items(), key=lambda kv: -kv[1][1])],
    'typ': [{'k': k, 'q26': v_} for k, v_ in vtyp.most_common(5)],
    'inv': {'listed': len(inv), 'stocked': len(stocked),
            'qoh': int(sum(num(r[ix('Free (QTY on Hand)')]) for r in inv.values())),
            'val': round(sum(num(r[ix('TCost Inc C')]) for r in inv.values())),
            'm12': int(sum(num(r[ix('12M Sales')]) for r in inv.values())),
            'sold12': sum(1 for r in inv.values() if num(r[ix('12M Sales')]) > 0),
            'nosale': sum(1 for r in stocked if num(r[ix('12M Sales')]) <= 0)}}
p = os.path.join(ROOT, 'lordco_data.json'); src = json.load(open(p, encoding='utf-8'))
chg = src.get('sellout') != out
print(f"Sell-out {first}~{last}월 수량 {out['qcum25']:,} → {out['qcum26']:,} · 환산 ${out['vcum25']:,} → ${out['vcum26']:,} · 마감 {cut} · 재고 {out['inv']['qoh']:,}개")
print('lordco_data.json 변경' if chg else '변경 없음', '(check only)' if '--check' in sys.argv else '')
if chg and '--check' not in sys.argv:
    src['sellout'] = out
    json.dump(src, open(p, 'w', encoding='utf-8'), ensure_ascii=False, indent=1); open(p, 'a').write('\n')
