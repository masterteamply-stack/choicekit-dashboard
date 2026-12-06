#!/usr/bin/env python3
"""lordco_data.json(단일 소스) → index.html · promo_dashboard_v10_6.html 동시 반영.
사용: 1) lordco_data.json의 order_usd/sales_usd/qty/prod/last_order_month 수정  2) python3 scripts/sync_lordco.py
 · 메인: _LORDCO_FILE (연관 오더 전년→당해 덮어쓰기)
 · 효과: SEPTEMBER_ACTIVITY.latam.steerstar.lordco, D.campaigns[NA], D.cust_delta, SS Lordco yoy
(--check 로 실행하면 파일을 쓰지 않고 변경 여부만 출력)"""
import json, re, sys, os
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
src = json.load(open(os.path.join(ROOT, 'lordco_data.json'), encoding='utf-8'))
L = src['last_order_month']; SL = src['last_sales_month']
o25, o26 = src['order_usd']['y25'], src['order_usd']['y26']
s25, s26 = src['sales_usd']['y25'], src['sales_usd']['y26']
q25, q26 = src['qty']['y25'], src['qty']['y26']
pad = lambda a: (list(a) + [0] * 12)[:12]
o25, o26, s25, s26, q25, q26 = map(pad, (o25, o26, s25, s26, q25, q26))
cum25, cum26 = sum(o25[:L]), sum(o26[:L])
yoy = (cum26 - cum25) / cum25 * 100
write = '--check' not in sys.argv
log = []

# ── 메인 ──
p = os.path.join(ROOT, 'index.html'); s = open(p, encoding='utf-8', newline='').read()
new = "const _LORDCO_FILE = { cust:'%s', last:%d, y25:%s, y26:%s };" % (src['customer'], L, json.dumps(o25[:L], separators=(',', ':')), json.dumps(o26[:L], separators=(',', ':')))
s2, n = re.subn(r"const _LORDCO_FILE = \{.*?\};", lambda _: new, s, count=1, flags=re.S); assert n == 1
if s2 != s: log.append('index.html 변경')
if write: open(p, 'w', encoding='utf-8', newline='').write(s2)

# ── 효과 ──
p = os.path.join(ROOT, 'promo_dashboard_v10_6.html'); s = open(p, encoding='utf-8', newline='').read(); t = s
lo = {'y25': o25, 'y26': o26, 's25': s25, 's26': s26, 'q25': q25, 'q26': q26, 'last26': L,
      'cum25': cum25, 'cum26': cum26, 'slast26': SL, 'scum25': sum(s25[:SL]), 'scum26': sum(s26[:SL]),
      'qcum25': sum(q25[:SL]), 'qcum26': sum(q26[:SL]), 'annual25': sum(o25), 'sannual25': sum(s25), 'ytd26': sum(o26), 'prod': src['prod'],
      # 2025 매출이 음수인 까닭 — 유치 당시 지급한 lift 가 매출에서 차감된 것
      'note_sales': src.get('note_sales', ''), 'lift_m25': src.get('lift_months25', []),
      'lift25': src.get('lift_sum25', 0), 'ship25': src.get('ship_sum25', 0),
      'note_oct26': src.get('note_oct26', ''),
      # Lordco 매장 판매(Sell-out) 수량 · 재고 — scripts/sync_lordco_sellout.py 가 채움
      'sellout': src.get('sellout')}
# lordco:{...} 는 키가 늘어도 깨지지 않게 괄호를 세어 끝을 찾음
def _obj_end(s, i):
    d = 0; q = None; j = i
    while j < len(s):
        c = s[j]
        if q:
            if c == '\\': j += 2; continue
            if c == q: q = None
        else:
            if c in '"\'': q = c
            elif c in '{[': d += 1
            elif c in '}]':
                d -= 1
                if d == 0: return j + 1
        j += 1
    raise ValueError('lordco 블록이 닫히지 않음')
_i = t.index('lordco:{'); _s = _i + len('lordco:')
t = t[:_s] + json.dumps(lo, ensure_ascii=False, separators=(',', ':')) + t[_obj_end(t, _s):]

def edit_json(t, name, fn):
    m = re.search(r'<script>const %s = (\{.*?\});?</script>' % name, t, re.S); obj = json.loads(m.group(1)); fn(obj)
    return t[:m.start(1)] + json.dumps(obj, ensure_ascii=False, separators=(',', ':')) + t[m.end(1):]

def fix_D(D):
    na = next(c for c in D['campaigns'] if c['region'] == 'NA')
    na['a25'] = na['all25'] = float(cum25); na['a26'] = na['all26'] = float(cum26); na['yoy'] = na['yoyA'] = yoy
    for x in na['mser']:
        if x['m'].startswith('2026'): x['cur'] = float(o26[int(x['m'][5:]) - 1])
    # 원장이 뒤로 늘어나면 새 달을 덧붙이고 마감일도 마지막 오더일로 옮김
    import calendar, datetime
    have = {x['m'] for x in na['mser']}
    for i in range(int(na['start'][5:7]) - 1, L):
        ym = '2026-%02d' % (i + 1)
        if ym not in have and o26[i]:
            dd = calendar.monthrange(2026, i + 1)[1]
            na['mser'].append({'m': ym, 'cur': float(o26[i]), 'prv': 0, 'yoy': None, 'days': dd, 'mdays': dd})
    na['mser'].sort(key=lambda x: x['m'])
    lod = src.get('last_order_date')
    if lod and lod > (na.get('cut') or ''):
        w0 = (na.get('wins') or [[na['start'], lod]])[0][0]
        od = (datetime.date.fromisoformat(lod) - datetime.date.fromisoformat(w0)).days + 1
        na.update(cut=lod, obs_end=lod, wins=[[w0, lod]], obs_days=od,
                  progress=round(od / na['days'] * 100, 1) if na.get('days') else na.get('progress'))
    na['d26'] = float(sum(o26)); na['mo_ord'] = float(o26[L - 1])
    for r in D['cust_delta']:
        if r['name'].strip() == src['customer']: r['a25'] = float(cum25); r['a26'] = float(cum26)
t = edit_json(t, 'D', fix_D)
def fix_SS(SS):
    for r in SS['rows']:
        if r['name'].strip() == src['customer']:
            r['yoy'] = round(yoy, 1)
            if 'o25' in r: r['o25'], r['o26'], r['last'] = cum25, cum26, L
t = edit_json(t, 'SS', fix_SS)

# CD.custs 의 lordco 도 같이 맞춤. sync_customer_orders.py 는 Sell-out 원장인 Lordco 를
# 건드리지 않으므로 여기서 안 쓰면 고객사 요약과 SteerStar 전년 대비가 카드와 어긋남.
def fix_CD(CD):
    for c in CD['custs']:
        if c.get('id') != 'lordco': continue
        c.update(y25=o25, y26=o26, last26=L, cut='2026-%02d' % L,
                 annual25=sum(o25), ytd26=sum(o26), cum25=cum25, cum26=cum26)
t = edit_json(t, 'CD', fix_CD)
if t != s: log.append('promo_dashboard_v10_6.html 변경')
if write: open(p, 'w', encoding='utf-8', newline='').write(t)
print(f'Lordco 오더 동기간 {cum25:,} → {cum26:,} ({yoy:+.1f}%) | 연간 2025 {sum(o25):,} | 2026 누적 {sum(o26):,}')
print('; '.join(log) or '변경 없음', '(check only)' if not write else '')
