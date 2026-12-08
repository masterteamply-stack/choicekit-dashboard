#!/usr/bin/env python3
"""SteerStar 에만 있는 파트너의 오더 미션을 캠페인 원장(D.campaigns · D.cust_delta)에 올림.

  python3 scripts/sync_steerstar_campaigns.py [--check]
  그 다음 sync_campaign_revenue.py · sync_customer_revenue.py · sync_kpi_bridge.py

왜 생겼나
  종합 보고의 연관 오더·대상 고객은 D.campaigns 를 더한 값인데, SteerStar 파트너 가운데
  Kailos(호주) · Retems(아제르바이잔) · Brabham(브라질)은 걸린 캠페인이 없어 통째로 빠져 있었다.
  (Lordco · Seri · Bauten · REFATRIX 는 각자 캠페인에 이미 들어 있음.)

무엇을 넣나 — 파트너마다 캠페인 한 줄(program = 'SteerStar 오더 미션')
  당해(a26) = SteerStar 공식 미션 실적(const SS 의 got). 미션이 정한 범위 그대로.
  전년(a25) = 미션과 같은 범위의 전년:
    kailos   목표가 '전년의 2배'라 목표 ÷ 2
    retems   2026 신규 고객이라 0
    brabham  전 품목 오더 미션 — 전년 같은 달 구간(1월~실적 마감 달)의 전 품목 오더(const CD)
  전 품목(all25·all26) = const CD 의 그 고객사 누계.
여러 번 돌려도 같은 결과(기존 줄을 지우고 다시 넣음)."""
import datetime, json, os, re, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
PROG = 'SteerStar 오더 미션'
PARTNERS = {'kailos': 'half_target', 'retems': 'new', 'brabham': 'cd_same_months'}
START = '2026-03-01'          # SteerStar 시작월 — 미션 집계도 3월부터

html = open(HTML, encoding='utf-8', newline='').read()
mD = re.search(r'<script>const D = (\{.*?\});</script>', html, re.S); D = json.loads(mD.group(1))
SS = json.loads(re.search(r'<script>const SS = (\{.*?\});?</script>', html, re.S).group(1))
CD = json.loads(re.search(r'<script>const CD = (\{.*?\});?</script>', html, re.S).group(1))
before = json.dumps([D['campaigns'], D['cust_delta']], ensure_ascii=False, sort_keys=True)
D['campaigns'] = [c for c in D['campaigns'] if c.get('program') != PROG]
D['cust_delta'] = [r for r in D['cust_delta'] if r.get('program') != PROG]
for cid, rule in PARTNERS.items():
    cd = next(c for c in CD['custs'] if c['id'] == cid)
    ss = next(r for r in SS['rows'] if r['name'].split()[0].upper() == cd['ss_name'].split()[0].upper())
    if ss.get('dropped') or not ss.get('tgt'): continue
    cut = ss.get('got_cut') or (CD['cut'] + '-28')
    a26 = round(float(ss['got']), 2)
    if rule == 'half_target': a25 = round(ss['tgt'] / 2, 2); basis = '전년 = 미션 목표 ÷ 2 (목표가 전년의 2배)'
    elif rule == 'new': a25 = 0.0; basis = '2026 신규 고객 — 전년 없음'
    else:
        a25 = float(sum(cd['y25'][:int(cut[5:7])])); basis = '전년 = 2025 1~%d월 전 품목 오더' % int(cut[5:7])
    st, en, ob = (datetime.date.fromisoformat(x) for x in (START, '2026-12-31', cut))
    # Chinese Vehicle Promotion 줄(sync_cn_promo.py 가 맨 끝에 다시 붙임) 앞에 넣어 두 스크립트가 순서를 두고 다투지 않게 함
    at = next((i for i, c in enumerate(D['campaigns']) if c.get('program') == 'Chinese Vehicle Promotion'), len(D['campaigns']))
    D['campaigns'].insert(at, {
        'code': cd['code'], 'customer': cd['name'], 'region': cd['region'], 'program': PROG, 'scope': 'ALL',
        'sell': 'SELL-IN', 'note': 'SteerStar 공식 미션 실적 기준 · ' + basis + ' · 대조군 미적용.',
        'streams': ['SELL_IN'], 'acts': 1, 'acts_run': 1, 'titles': [ss.get('act') or 'SteerStar'], 'subs': [ss.get('sub') or ''],
        'spans': [[START, '2026-12-31', 1]], 'start': START, 'end': '2026-12-31', 'obs_end': cut, 'cut': cut, 'started': True,
        'days': (en - st).days + 1, 'obs_days': (ob - st).days + 1, 'progress': round(((ob - st).days + 1) / ((en - st).days + 1) * 100, 1),
        'cost': 0.0, 'exp': 0.0, 'so_t': 0.0, 'so_r': 0.0, 'a25': a25, 'a26': a26, 'q25': 0, 'q26': 0, 'o25': 0, 'o26': 0,
        's25': 0, 's26': 0, 'all25': float(cd['cum25']), 'all26': float(cd['cum26']),
        'yoy': round((a26 - a25) / a25 * 100, 1) if a25 else None,
        'yoyA': round((cd['cum26'] - cd['cum25']) / cd['cum25'] * 100, 1) if cd['cum25'] else None,
        'countries': [cd['country_ko']], 'custs': [cd['name']], 'excl_ck': [], 'cust_scoped': False, 'n_cust': 1, 'n_ctrl': 0,
        'c25': 0, 'c26': 0, 'd25': 0.0, 'd26': 0.0, 'did_end': cut, 'did_days': 0, 'did_clip': False, 'wins': [[START, cut]], 'gaps': 0,
        'cyoy': None, 'dyoy': None, 'cf': None, 'incr': None, 'mo_ord': 0, 'loc': cd['country_ko'],
        'sku_disp': '미션 %s%%' % (('%.1f' % ss['rate']) if ss.get('rate') is not None else '–'), 'ord_sku': 0, 'tgt_sku': 0,
        'oct_all': None, 'oct_all_q': None, 'oct_all_n': None, 'ytd_all': None, 'ytd_all_q': None, 'mser': []})
    D['cust_delta'].append({'code': str(cd['code']), 'name': cd['name'], 'country': cd['country'].upper(), 'region': cd['region'],
                            'program': PROG, 'a25': a25, 'a26': a26})
    print(f"{cd['region']:<8}{cd['name']:<36} 전년 ${a25:>10,.0f} → 당해 ${a26:>10,.0f}  (~{cut}) · {basis}")
chg = before != json.dumps([D['campaigns'], D['cust_delta']], ensure_ascii=False, sort_keys=True)
print('변경 있음' if chg else '변경 없음')
if chg and '--check' not in sys.argv:
    open(HTML, 'w', encoding='utf-8', newline='').write(
        html[:mD.start(1)] + json.dumps(D, ensure_ascii=False, separators=(',', ':')) + html[mD.end(1):])
