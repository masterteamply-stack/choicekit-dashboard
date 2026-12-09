#!/usr/bin/env python3
"""SteerStar 2026 management.xlsx → promo_dashboard_v10_6.html 의 const SS / const CD.mission 갱신.

  python3 scripts/sync_steerstar.py --xlsx "SteerStar_2026_management.xlsx"
  python3 scripts/sync_steerstar.py --xlsx <파일> --check     # 쓰지 않고 변경 여부만

읽는 시트
  SteerStar Plan  활동·메인미션·BizRewards·메모·채널
  Mission order   파트너별 월별 오더(미션 기간) · 괄호 친 달은 미션 기간 밖(참고)
  Mission lead    파트너별 월별 설문 참여 수
  예산            예산 항목·금액·내용

반영되는 화면
  · SteerStar 탭 — 파트너별 오더 미션, 활동 계획과 진행 메모, 예산 집행, 월별 추이
  · 설문 인사이트 탭 — 파트너별 설문 진행(SS.rows 의 leads/lser)
  · 고객사 요약(전체 권역) — SteerStar 오더 미션 / 설문 리드 열 (const CD 의 mission)

오더 '실적'은 각 미션이 약속한 기준(SERI 는 이벤트 기간 오더, Lordco 는 Sell-out)이라
원장에서 다시 뽑지 않고 이 파일의 값을 그대로 씀. 영업 Order Target 과는 무관함.
"""
import json, os, re, sys, unicodedata

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
LEAD_TGT = 200          # 설문 참여 수 목표 — 전사 공통

# 원본 엑셀 문구를 화면용으로 고쳐 쓰는 곳.
# 엑셀을 다시 받아 돌려도 이 문구가 유지되게 여기에 적어 둠
# (엑셀 쪽이 먼저 고쳐지면 이 줄을 지우면 됨).
SUB_FIX = {
    'Seri Wathana Enterprise Co., Ltd.':
        ('이벤트기간 (4/19~10/31) 오더 $180,000 창출',
         'Seri Expo 이후 (4~11월) 오더 $180,000 창출'),
}
# 설문 미션을 다른 미션으로 바꾼 파트너.
# 엑셀에는 설문 목표 200건이 그대로 남아 있어 돌릴 때마다 '6.5% 미달'로 되돌아오므로
# 여기에 전환 사실을 적어 둔다. 전환된 곳은 leads/lead_tgt/lead_rate 를 모두 None 으로
# 비워 전사 설문 집계의 분모·분자에서 빠지고, 화면에는 전환 미션 결과로 판정된다.
# (폐지된 미션을 0% 로 남기면 남은 파트너의 달성률이 실제보다 낮게 보인다.)
LEAD_CONV = {
    'Kailos International': dict(
        **{'from': '설문 리드 수집 200건'},
        to='신규 SKU 추가 — 오더 품번 확대',
        goal='180 SKU (작년 168 SKU)', got='200 SKU', pct=111.1,
        rate_txt='200 SKU · 111% 초과 달성',
        ok=True, closed=True, leads_pre=13,
        why='호주는 마케팅 활동보다 재고를 확보해 요청 즉시 납품하는 것이 브랜드 인지도에 '
            '더 기여한다는 현지 의견을 반영해, 리드 수집을 신규 SKU 확대로 바꿨음.',
        src='SteerStar 2026 management · 영업 확인 (2026-12)'),
}

# 비고(note) 도 같은 방식으로 고정함
NOTE_FIX = {
    'Retems Logistics':
        ('첫 오더도 아직 현지에 도착하지않아 추가 SteerStar 활동이 불가한 상황',
         '첫 오더 물량이 나갔고 백오더 없음. 추가 오더는 11월 입수 예정이라 오더 미션 달성은 확실시됨'),
}
MONTHS = [f'{i}월' for i in range(1, 13)]
DROP = '26 SteerStar 제외'


def txt(v):
    if v is None: return ''
    s = unicodedata.normalize('NFC', str(v)).strip()
    return '' if s == '-' else re.sub(r'\s*\n\s*', ' · ', s)


def _fix(table, name, s, what):
    """엑셀 문구를 화면용으로 바꿔 줌. 원문이 예상과 다르면 건드리지 않고 그대로 둠."""
    f = table.get(name)
    if not f: return s
    old, new = f
    if s.strip() == old: return new
    if s.strip() == new: return s
    print('  ※ %s 의 %s 가 예상과 달라 그대로 둠: %r' % (name, what, s[:60]))
    return s


def sub_fix(name, s):  return _fix(SUB_FIX, name, s, '미션 문구')
def note_fix(name, s): return _fix(NOTE_FIX, name, s, '비고')


def num(v):
    """숫자면 (값, False), 괄호 친 문자열이면 (값, True) = 미션 기간 밖, 그 외 None."""
    if isinstance(v, (int, float)): return float(v), False
    s = str(v or '').strip().replace(',', '')
    m = re.fullmatch(r'\((\d+(?:\.\d+)?)\)', s)
    if m: return float(m.group(1)), True
    try: return float(s), False
    except ValueError: return None, False


def sheet(wb, name):
    return [list(r) for r in wb[name].iter_rows(values_only=True)]


xl = sys.argv[sys.argv.index('--xlsx') + 1] if '--xlsx' in sys.argv else None
if not xl:
    print('--xlsx <SteerStar management.xlsx> 가 필요함.'); sys.exit(1)
import openpyxl
wb = openpyxl.load_workbook(xl, data_only=True)

# ── 1) SteerStar Plan
plan = {}
order_of = []
region = ''
for r in sheet(wb, 'SteerStar Plan')[1:]:
    r = (r + [None] * 22)[:22]
    name = txt(r[2])
    if not name: continue
    region = txt(r[0]) or region
    ch = [txt(r[i]) for i in (3, 4, 5, 6, 7) if txt(r[i])]
    plan[name] = dict(region=region, country=txt(r[1]), name=name,
                      act=txt(r[8]), when=txt(r[9]).replace('Arpil', 'April'),
                      main=txt(r[10]), sub=sub_fix(name, txt(r[12])),
                      # BizRewards 는 금액만 적힌 칸과 설명이 적힌 칸이 섞여 있음
                      credit=(f'${int(r[19]):,}' if isinstance(r[19], (int, float)) else txt(r[19])),
                      note=note_fix(name, txt(r[20])), ch=ch,
                      dropped=(txt(r[12]) == DROP))
    order_of.append(name)

# ── 2) Mission order / Mission lead
orders, leads = {}, {}
for r in sheet(wb, 'Mission order')[1:]:
    r = (r + [None] * 19)[:19]
    name = txt(r[2])
    if not name: continue
    tgt, _ = num(r[4])
    ser, pre = [], []
    for i, m in enumerate(MONTHS):
        v, is_pre = num(r[5 + i])
        if v is None: continue
        (pre if is_pre else ser).append(dict(m=m, v=round(v, 1)))
    orders[name] = dict(tgt=tgt or 0.0, ser=ser, pre=pre,
                        got=round(sum(x['v'] for x in ser), 2),
                        pre_sum=round(sum(x['v'] for x in pre), 2) or None)
for r in sheet(wb, 'Mission lead')[1:]:
    r = (r + [None] * 18)[:18]
    name = txt(r[2])
    if not name or name not in plan: continue
    ser = []
    for i, m in enumerate(MONTHS):
        v, _ = num(r[4 + i])
        if v: ser.append(dict(m=m, v=int(v)))
    leads[name] = dict(ser=ser, n=int(sum(x['v'] for x in ser)))

# ── 3) 현재 블록(전년 대비는 고객사 오더 원장에서 가져옴)
html = open(HTML, encoding='utf-8', newline='').read()
mCD = re.search(r'<script>const CD = (\{.*?\});</script>', html, re.S)
mSS = re.search(r'<script>const SS = (\{.*?\});</script>', html, re.S)
if not (mCD and mSS):
    print('CD 또는 SS 블록을 찾지 못했음.'); sys.exit(1)
CD, SSold = json.loads(mCD.group(1)), json.loads(mSS.group(1))
# 전년 대비는 '고객사 전체 오더 누계(1~L월)' 의 증감이다. 비율만 두면 무엇의 비율인지
# 알 수 없어 밑값(전년·당해)과 집계월도 같이 담는다.
yoy_of, base_of = {}, {}
for c in CD['custs']:
    p, q = c.get('cum25') or 0, c.get('cum26') or 0
    k = c.get('ss_name') or c['name']
    yoy_of[k] = round((q - p) / p * 100, 1) if p else None
    base_of[k] = dict(o25=p, o26=q, last=c.get('last26'))

# ── 4) SS.rows
rows = []
for name in order_of:
    p = plan[name]
    o = orders.get(name, dict(tgt=0.0, ser=[], pre=[], got=0.0, pre_sum=None))
    l = leads.get(name, dict(ser=[], n=0))
    drop = p['dropped']
    tgt, got = (0.0, 0.0) if drop else (o['tgt'], o['got'])
    rows.append(dict(
        region=p['region'], file_region='', country=p['country'], name=name,
        act=p['act'], when=p['when'], main=p['main'], sub=p['sub'],
        tgt=tgt, got=got, rate=(round(got / tgt * 100, 1) if tgt else None),
        leads=l['n'], lead_tgt=(0 if drop else LEAD_TGT),
        lead_rate=(None if drop else round(l['n'] / LEAD_TGT * 100, 1)),
        oser=o['ser'], opre=o['pre'], lser=l['ser'], pre_sum=o['pre_sum'],
        credit=p['credit'], note=p['note'], dropped=drop, ch=p['ch'],
        yoy=yoy_of.get(name), **(base_of.get(name) or {})))

# 설문 미션을 전환한 파트너는 설문 칸을 비우고 전환 내용을 붙인다 (LEAD_CONV 참고)
for r in rows:
    cv = LEAD_CONV.get(r['name'])
    if not cv or r['dropped']: continue
    r['conv'] = dict(cv)
    r['leads'] = r['lead_tgt'] = r['lead_rate'] = None
    r['lser'] = []
    print(f"  설문 미션 전환 — {r['name']}: {cv['from']} → {cv['to']} ({cv['rate_txt']})")

live = [r for r in rows if not r['dropped']]
scored = [r for r in live if r['tgt']]
lrows = [r for r in live if r['lead_tgt'] is not None]   # 전환된 곳은 설문 집계 제외
conv_rows = [r for r in live if r.get('conv')]
S = lambda a, k: round(sum(r[k] or 0 for r in a), 2)
tot_tgt, tot_got = S(scored, 'tgt'), S(scored, 'got')
# 설문 합계에는 전환 파트너가 전환 전 모은 설문(leads_pre)도 넣는다(2026-12-09 확정). 목표는 설문 미션 파트너만.
lead = int(S(lrows, 'leads')) + sum(int(r['conv'].get('leads_pre') or 0) for r in conv_rows)
ltgt = int(S(lrows, 'lead_tgt'))

budget = [dict(k=txt(r[0]), v=float(r[1] or 0), d=txt(r[2]).replace(' · ', '\n'))
          for r in sheet(wb, '예산')[1:] if txt(r[0])]
btot = next((b['v'] for b in budget if b['k'] == '총 예산'), SSold.get('btot'))

# 업로드 경로의 해시 접두사(8ea25dd8-...)는 떼고 원래 파일 이름만 남김
src_name = re.sub(r'^[0-9a-f]{8,}-', '', os.path.basename(xl)).replace('_', ' ')
SS = dict(src=src_name, lead_target=LEAD_TGT,
          n=len(live), n_live=len(live), n_drop=len(rows) - len(live),
          tot_tgt=tot_tgt, tot_got=tot_got,
          tot_rate=(round(tot_got / tot_tgt * 100, 1) if tot_tgt else None),
          leads=lead, lead_tgt=ltgt,
          lead_rate=(round(lead / ltgt * 100, 1) if ltgt else None),
          hit=sum(1 for r in scored if (r['rate'] or 0) >= 100),
          lead_hit=sum(1 for r in lrows if (r['lead_rate'] or 0) >= 100),
          n_lead=len(lrows), n_conv=len(conv_rows),
          n_scored=len(scored), months=MONTHS,
          mser=SSold.get('mser', []), budget=budget, btot=btot, rows=rows)

# ── 5) CD.custs 의 mission
by_name = {r['name']: r for r in rows}
touched = []
for c in CD['custs']:
    r = by_name.get(c.get('ss_name') or c['name'])
    if not r: continue
    m = c.setdefault('mission', {})
    m.update(act=r['act'], when=r['when'], main=r['main'], sub=r['sub'],
             tgt=r['tgt'], got=r['got'], rate=r['rate'],
             leads=r['leads'], lead_tgt=r['lead_tgt'], lead_rate=r['lead_rate'],
             pre_sum=r['pre_sum'], credit=r['credit'], note=r['note'],
             dropped=r['dropped'], ch=r['ch'], yoy=r['yoy'])
    if r.get('conv'): m['conv'] = dict(r['conv'])
    else: m.pop('conv', None)
    touched.append(c['id'])

J = lambda o: json.dumps(o, ensure_ascii=False, separators=(',', ':'))
out = html[:mSS.start()] + '<script>const SS = ' + J(SS) + ';</script>' + html[mSS.end():]
m2 = re.search(r'<script>const CD = \{.*?\};</script>', out, re.S)
out = out[:m2.start()] + '<script>const CD = ' + J(CD) + ';</script>' + out[m2.end():]
changed = out != html

if '--check' in sys.argv:
    print('변경 있음' if changed else '변경 없음'); sys.exit(0)
if changed:
    open(HTML, 'w', encoding='utf-8', newline='').write(out)

print(f"SteerStar {len(rows)}곳 (진행 {len(live)} · 제외 {SS['n_drop']}) · 자료 {SS['src']}")
print(f"오더 미션 {tot_got:,.0f} / {tot_tgt:,.0f} = {SS['tot_rate']}% · 넘긴 곳 {SS['hit']}/{len(scored)}")
print(f"설문 {lead:,} / {ltgt:,} = {SS['lead_rate']}% · 목표 달성 {SS['lead_hit']}곳")
print(f"{'파트너':34}{'목표':>11}{'실적':>12}{'달성률':>8}{'리드':>7}  메모")
for r in rows:
    print(f"  {r['name'][:30]:32}{r['tgt']:>11,.0f}{r['got']:>12,.0f}"
          f"{(f'{r['rate']:.0f}%' if r['rate'] is not None else '–'):>8}{r['leads']:>7}  {r['note'][:40]}")
print(f"\nCD.mission 갱신: {', '.join(touched)}")
print('promo_dashboard_v10_6.html ' + ('갱신됨' if changed else '변경 없음'))
