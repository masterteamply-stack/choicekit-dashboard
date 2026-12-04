#!/usr/bin/env python3
"""LATAM CTR MarketFit — 대상 SKU 목록(모델군별 게시일) × 연관 오더 원장을 다시 집계해
latam_marketfit.json 을 갱신하고 promo_dashboard_v10_6.html 의 const MF 를 갈아끼움.

게시날짜 = 그 모델군 품번의 프로모션 적용 시작일. 품번마다 자기 게시일 이후 오더만 셈.
사용: python3 scripts/sync_latam_marketfit.py [--xlsx <대상 SKU 파일>] [--check]
  · --xlsx 를 주면 그 파일에서 대상 목록을 다시 읽어 json 을 새로 씀.
  · 주지 않으면 json 의 rows 를 그대로 쓰고 원장 집계만 다시 함.

원장 (2026-12 부터)
  받은 통합 파일(LATAM_MarketFit_SKU_11월.xlsx)에 SAP 수주오더 시트(JAN-NOV Order Data)가
  같이 온다. 그 시트가 있으면 대상 품번 행만 뽑아 latam_marketfit_orders.csv 로 떨궈 두고
  그걸 원장으로 쓴다. orders.csv 의 MarketFit 행은 32종 · 09-21 에서 멈춰 있고 SAP 과
  금액이 다른 줄도 있어, 이 블록은 SAP 시트 하나로 센다.
    · 멕시코 · 브라질 오더는 뺌 (D.campaigns 의 excl_ck — Mexico Awakening · SteerStar 몫)
    · PLUSCAR S.A · SUPER REPUESTOS 의 08-01~10-31 오더는 뺌 (로컬 SELL-OUT 몫 —
      sync_sku_impact.py 의 CARVE 와 같은 구간)
  게시 전후 비교(ba)는 파일의 'MARKETFIT SKU 수주오더 현황' 시트 값을 그대로 옮긴다
  (오더 건수·수량의 월평균 · 전 권역 고객 기준이라 위 금액 집계와 대상 행이 다름).
  SAP 원장으로 셌을 때는 D.campaigns 의 MarketFit 당해 금액·마감일도 같이 맞춘다.
  전년(a25)은 만든 기준을 baseline_data 로 재현하지 못해 손대지 않는다."""
import json, os, re, sys, csv, collections, datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
JS = os.path.join(ROOT, 'latam_marketfit.json')
src = json.load(open(JS, encoding='utf-8'))

xlsx = None
if '--xlsx' in sys.argv:
    xlsx = sys.argv[sys.argv.index('--xlsx') + 1]

groups = collections.OrderedDict()
LEDGER = os.path.join(ROOT, 'latam_marketfit_orders.csv')
EXCL_CTRY = ('멕시코', '브라질')
CARVE = {'PLUSCAR S.A': ('2026-08-01', '2026-10-31'), 'SUPER REPUESTOS': ('2026-08-01', '2026-10-31')}
ba, sap_rows, sap_cut, year = {}, None, None, 2026


def day(v):
    """게시날짜 — 날짜 셀이 아니라 '11월 17일' 같은 글자로 적힌 줄이 있음."""
    if isinstance(v, (datetime.datetime, datetime.date)): return v.strftime('%Y-%m-%d')
    m = re.match(r'^\s*(\d{1,2})월\s*(\d{1,2})일', str(v or ''))
    if m: return '%d-%02d-%02d' % (year, int(m.group(1)), int(m.group(2)))
    return str(v or '')[:10]


if xlsx:
    import openpyxl
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    an = next((n for n in wb.sheetnames if '수주오더 현황' in n), None)
    if an:
        G = [list(r) for r in wb[an].iter_rows(max_row=40, values_only=True)]
        for r in G[:9]:
            if r and str(r[0] or '').strip() == '기준연도' and r[2]: year = int(r[2])
        hi = next((i for i, r in enumerate(G) if r and str(r[0] or '').strip() == 'make'), None)
        if hi is not None:
            H = [str(x).strip() if x is not None else '' for x in G[hi]]
            ix = lambda k: H.index(k)
            for r in G[hi + 1:]:
                if not r or not r[0]: break
                f = lambda k: (r[ix(k)] if isinstance(r[ix(k)], (int, float)) else None)
                ba[(str(r[0]).strip(), str(r[1]).strip())] = {
                    'pre_d': f('게시 전 일수'), 'pre_n': f('게시 전 오더건수'), 'pre_mn': f('게시 전 월평균건수'),
                    'post_d': f('게시 후 일수'), 'post_n': f('게시 후 오더건수'), 'post_mn': f('게시 후 월평균건수'),
                    'chg_n': f('건수 증감률'), 'pre_q': f('게시 전 오더수량'), 'pre_mq': f('게시 전 월평균수량'),
                    'post_q': f('게시 후 오더수량'), 'post_mq': f('게시 후 월평균수량'), 'chg_q': f('수량 증감률')}
    ws = wb['MARKETFIT SKU LIST'] if 'MARKETFIT SKU LIST' in wb.sheetnames else wb['Sheet1']
    for r in ws.iter_rows(min_row=2, max_col=11, values_only=True):
        if not r[8]: continue
        key = (str(r[0]).strip(), str(r[1]).strip(), day(r[9]))
        g = groups.setdefault(key, dict(make=key[0], model=key[1], start=key[2],
            yr=(str(int(r[4])) if r[4] else '') + '~' + (str(int(r[5])) if r[5] else ''), skus=[]))
        c = str(r[8]).strip()
        if c not in g['skus']: g['skus'].append(c)
else:
    for r in src['rows']:
        groups[(r['make'], r['model'], r['start'])] = dict(r)

start = {}
for g in groups.values():
    for c in g['skus']:
        start[c] = min(start.get(c, '9999'), g['start'])

# ── 원장
if xlsx:
    sn = next((n for n in wb.sheetnames if 'Order Data' in n), None)
    if sn:
        it = wb[sn].iter_rows(values_only=True)
        h = [str(x).strip() if x is not None else '' for x in next(it)]
        I = {k: h.index(k) for k in ('CTR Code', '생성일', '국가(명)', '판매처', '판매처(명)', '자재(명)',
                                     '오더 수량', '정가(USD)')}
        sap_rows, sap_cut, cut_out = [], '', collections.Counter()
        for r in it:
            if not r or r[I['CTR Code']] is None: continue
            d = day(r[I['생성일']]); sap_cut = max(sap_cut, d)
            c = str(r[I['CTR Code']]).strip()
            if c not in start: continue
            ct = str(r[I['국가(명)']] or '').strip(); cu_ = str(r[I['판매처(명)']] or '').strip()
            if ct in EXCL_CTRY:
                cut_out[ct] += float(r[I['정가(USD)']] or 0); continue
            cv = CARVE.get(cu_)
            if cv and cv[0] <= d <= cv[1]:
                cut_out[cu_ + ' (SELL-OUT 기간)'] += float(r[I['정가(USD)']] or 0); continue
            sap_rows.append({'CTR Code': c, 'order date': d, 'country': ct, 'customer': cu_,
                             'Customer_No': str(r[I['판매처']] or '').strip(),
                             'product': str(r[I['자재(명)']] or '').strip(),
                             'qty': float(r[I['오더 수량']] or 0), 'amount': round(float(r[I['정가(USD)']] or 0), 2)})
        sap_rows.sort(key=lambda r: (r['order date'], r['CTR Code'], r['customer']))
        src['ledger_excl'] = {k: round(v) for k, v in cut_out.items()}
        src['ledger_cut'] = sap_cut
        if '--check' not in sys.argv:
            with open(LEDGER, 'w', encoding='utf-8', newline='') as f:
                w = csv.DictWriter(f, fieldnames=list(sap_rows[0].keys())); w.writeheader(); w.writerows(sap_rows)
    wb.close()
if sap_rows is not None:
    orders, cut, led = sap_rows, sap_cut, 'sap'
elif os.path.exists(LEDGER):
    orders = list(csv.DictReader(open(LEDGER, encoding='utf-8')))
    cut, led = src.get('ledger_cut') or max(r['order date'] for r in orders), 'sap'
else:
    orders = [r for r in csv.DictReader(open(os.path.join(ROOT, 'orders.csv'), encoding='utf-8-sig'))
              if r['promotion_category'].strip() == 'CTR MarketFit Campaign']
    cut, led = max(r['order date'] for r in orders), 'csv'
per = collections.defaultdict(lambda: {'q': 0.0, 'a': 0.0, 'cust': set()})
pre = collections.defaultdict(float)
for r in orders:
    c = r['CTR Code'].strip()
    if c not in start: continue
    d, a, q = r['order date'], float(r['amount'] or 0), float(r['qty'] or 0)
    if d >= start[c]:
        v = per[c]; v['q'] += q; v['a'] += a; v['cust'].add(r['customer'].strip())
    else:
        pre[c] += a

# 국가 × 고객사 — 이 캠페인은 다루는 품번·금액이 작아서 모델군보다 '어느 나라
# 어느 고객이 몇 종을 얼마에 사갔나' 가 더 읽힌다.
# 원장의 국가명이 한글·영문으로 섞여 있어(ECUADOR / 에콰도르) 그대로 묶으면
# 같은 고객사가 두 줄로 쪼개진다. 한글로 통일한다.
CTRY = {'ECUADOR': '에콰도르', 'PERU': '페루', 'COLOMBIA': '콜롬비아', 'CHILE': '칠레',
        'GUATEMALA': '과테말라', 'PANAMA': '파나마', 'ARGENTINA': '아르헨티나',
        'COSTA RICA': '코스타리카', 'BARBADOS': '바베이도스', 'PARAGUAY': '파라과이',
        'GUYANA': '가이아나', 'DOMINICAN REPUBLIC': '도미니카 공화국',
        'PUERTO RICO': '푸에르토리코', 'BRAZIL': '브라질', 'EL SALVADOR': '엘살바도르',
        'HONDURAS': '온두라스', 'MEXICO': '멕시코', 'BOLIVIA': '볼리비아',
        'NICARAGUA': '니카라과', 'URUGUAY': '우루과이', 'VENEZUELA': '베네수엘라',
        'TRINIDAD AND TOBAGO': '트리니다드토바고', 'SURINAME': '수리남',
        'JAMAICA': '자메이카', 'BELIZE': '벨리즈', 'HAITI': '아이티',
        'CUBA': '쿠바', 'SAINT LUCIA': '세인트루시아'}
def ctry(v):
    v = (v or '').strip()
    return CTRY.get(v.upper(), v)
# 제품명이 'STABILIZER LINK' / 'STABILIZER LINK ASSY' 처럼 갈려 있어 그대로 세면
# 같은 품종이 둘로 쪼개짐. 꼬리말을 떼어 한 이름으로 모은다.
def part(v):
    v = (v or '').strip().upper()
    v = re.sub(r'\s+(ASSY|AM|ASS.Y)$', '', v)
    v = re.sub(r'^S/LINK$', 'STABILIZER LINK', v)
    return v or '(미지정)'
# 품번 → 모델군 (MF 의 대상 목록 기준). 한 품번이 두 군에 걸리면 금액을 나눠 센다.
grp = collections.defaultdict(list)
for g in groups.values():
    for c in g['skus']: grp[c].append(g['make'] + ' ' + g['model'])

cu = collections.defaultdict(lambda: {'sku': set(), 'q': 0.0, 'a': 0.0, 'n': 0,
                                      'first': '9999', 'last': '',
                                      'part': collections.Counter(),
                                      'model': collections.Counter()})
for r in orders:
    c = r['CTR Code'].strip()
    if c not in start: continue
    d = r['order date']
    if d < start[c]: continue
    k = (ctry(r['country']), r['customer'].strip())
    v = cu[k]
    amt = float(r['amount'] or 0)
    v['sku'].add(c); v['q'] += float(r['qty'] or 0); v['a'] += amt
    v['n'] += 1
    v['part'][part(r['product'])] += amt
    for m in grp.get(c, []): v['model'][m] += amt / len(grp[c])
    if d < v['first']: v['first'] = d
    if d > v['last']: v['last'] = d
cust_rows = sorted(
    [{'country': k[0], 'cust': k[1], 'sku': len(v['sku']), 'q': round(v['q']),
      'a': round(v['a']), 'n': v['n'], 'first': v['first'], 'last': v['last'],
      'avg': round(v['a'] / len(v['sku'])) if v['sku'] else 0,
      'part': (v['part'].most_common(1)[0][0] if v['part'] else ''),
      'part_pct': (round(v['part'].most_common(1)[0][1] / v['a'] * 100) if v['part'] and v['a'] else None),
      'part_n': len(v['part']),
      'model': (v['model'].most_common(1)[0][0] if v['model'] else ''),
      'model_pct': (round(v['model'].most_common(1)[0][1] / v['a'] * 100) if v['model'] and v['a'] else None),
      'model_n': len(v['model'])}
     for k, v in cu.items()], key=lambda x: -x['a'])
_pt = collections.Counter(); _md = collections.Counter()
for v in cu.values():
    _pt.update(v['part']); _md.update(v['model'])
cust_tot = {'top_part': [{'k': k, 'a': round(a)} for k, a in _pt.most_common(4)],
            'top_model': [{'k': k, 'a': round(a)} for k, a in _md.most_common(4)],
            'n_country': len({x['country'] for x in cust_rows}),
            'n_cust': len(cust_rows),
            'sku': len({c for v in cu.values() for c in v['sku']}),
            'a': round(sum(x['a'] for x in cust_rows)),
            'q': round(sum(x['q'] for x in cust_rows)),
            'n': sum(x['n'] for x in cust_rows)}

rows = []
for g in groups.values():
    hit = [c for c in g['skus'] if c in per]
    if ba.get((g['make'], g['model'])): g['ba'] = ba[(g['make'], g['model'])]
    rows.append(dict(make=g['make'], model=g['model'], yr=g.get('yr', ''), start=g['start'], ba=g.get('ba'),
        n=len(g['skus']), hit=len(hit), skus=g['skus'],
        q=round(sum(per[c]['q'] for c in hit)), a=round(sum(per[c]['a'] for c in hit)),
        cust=len(set().union(*[per[c]['cust'] for c in hit])) if hit else 0,
        started=g['start'] <= cut))
rows.sort(key=lambda r: r['start'])
tot = dict(n=len(start), hit=len(per), groups=len(rows),
           q=round(sum(v['q'] for v in per.values())), a=round(sum(v['a'] for v in per.values())),
           cust=len(set().union(*[v['cust'] for v in per.values()])) if per else 0,
           pre_n=len(pre), pre_a=round(sum(pre.values())))
if xlsx:
    src['source_file'] = re.sub(r'^[0-9a-f]{8,}-', '', os.path.basename(xlsx))
    src['asof'] = datetime.date.today().isoformat()
    src.pop('sku_check', None)
src.update(rows=rows, tot=tot, cut=cut, cust_rows=cust_rows, cust_tot=cust_tot,
           ledger=('SAP 수주오더 (JAN-NOV Order Data · ~' + cut + ')') if led == 'sap'
                  else ('orders.csv (연관 오더 원장 · ~' + cut + ')'),
           note_pre='게시일 이전 오더는 캠페인 실적에서 뺐음 — %d종 $%s.' % (tot['pre_n'], format(tot['pre_a'], ',')))

MF = {k: src[k] for k in ('source_file', 'asof', 'ledger', 'cut', 'note', 'note_pre',
                          'rows', 'tot', 'cust_rows', 'cust_tot')}
if src.get('ledger_excl'): MF['ledger_excl'] = src['ledger_excl']
f = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
html = open(f, encoding='utf-8', newline='').read()
if led == 'sap':
    # D.campaigns 의 MarketFit — 당해 금액을 이 블록과 같은 값으로, 마감일을 원장 끝으로.
    mD = re.search(r'<script>const D = (\{.*?\});</script>', html, re.S)
    Dd = json.loads(mD.group(1))
    mc = next((c for c in Dd['campaigns'] if c.get('program') == 'CTR MarketFit Campaign'), None)
    if mc:
        mon = collections.Counter()
        for r in orders:
            c = r['CTR Code'].strip()
            if c in start and r['order date'] >= start[c]: mon[r['order date'][:7]] += float(r['amount'] or 0)
        w0 = (mc.get('wins') or [[mc['start'], cut]])[0][0]
        obsd = (datetime.date.fromisoformat(cut) - datetime.date.fromisoformat(w0)).days + 1
        print('  D.campaigns MarketFit  a26 $%s → $%s · 마감 %s → %s · 전년 $%s 는 그대로(기준 재현 불가)'
              % (format(round(mc['a26']), ','), format(tot['a'], ','), mc.get('cut'), cut, format(round(mc['a25']), ',')))
        a26 = round(sum(float(r['amount'] or 0) for r in orders
                        if r['CTR Code'].strip() in start and r['order date'] >= start[r['CTR Code'].strip()]), 2)
        mc.update(a26=a26, all26=a26, cut=cut, obs_end=cut, wins=[[w0, cut]], obs_days=obsd,
                  progress=round(obsd / mc['days'] * 100, 1) if mc.get('days') else mc.get('progress'),
                  yoy=((a26 - mc['a25']) / mc['a25'] * 100) if mc.get('a25') else None,
                  mo_ord=round(mon.get(cut[:7], 0.0)), prev_stale=True)
        mc['yoyA'] = mc['yoy']
        sm = (Dd.get('scope_meta') or {}).get(mc.get('scope'))
        if sm:
            sm.update(rule='월간 컨텐츠 게시분 %d종 · %d개 모델군(%s) — 품번마다 자기 게시일 이후 오더만. 전년은 9월 마감 때 값이라 당해와 구간이 다름'
                           % (tot['n'], len(rows), ' · '.join('%s %s %s' % (r['start'][5:], r['make'], r['model']) for r in rows)),
                      n_list=tot['n'], n_sku=tot['hit'])
        html2 = html[:mD.start(1)] + json.dumps(Dd, ensure_ascii=False, separators=(',', ':')) + html[mD.end(1):]
    else:
        html2 = html
else:
    html2 = html
new = '<script>const MF = ' + json.dumps(MF, ensure_ascii=False, separators=(',', ':')) + ';</script>'
pat = re.compile(r'<script>const MF = \{.*?\};</script>', re.S)
out = pat.sub(lambda _: new, html2, count=1) if pat.search(html2) else None
if out is None:
    print('MF 블록을 찾지 못했음 — 대시보드에 먼저 삽입이 필요함.'); sys.exit(1)
changed = out != html
if '--check' in sys.argv:
    print('변경 있음' if changed else '변경 없음'); sys.exit(0)
json.dump(src, open(JS, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
if changed:
    open(f, 'w', encoding='utf-8', newline='').write(out)
print(f"LATAM MarketFit · 대상 {tot['n']}종 / {tot['groups']}개 모델군 · 전환 {tot['hit']}종 ({tot['hit']/tot['n']*100:.0f}%)")
print(f"금액 ${tot['a']:,} · 수량 {tot['q']:,} · 고객 {tot['cust']}곳 · 원장 ~{cut}")
print(f"국가 {cust_tot['n_country']}곳 · 고객사 {cust_tot['n_cust']}곳 · 전환 {cust_tot['sku']}종 · ${cust_tot['a']:,}")
print('promo_dashboard_v10_6.html ' + ('갱신됨' if changed else '변경 없음'))
