#!/usr/bin/env python3
"""국내 전략고객(세종파츠플러스) 오더 원자료 → orders.csv 의 KOREA 행 교체 + 캠페인 수치.

  python3 scripts/sync_orders_korea.py --src "2026 Choice Kit 통합.xlsx"
  python3 scripts/sync_orders_korea.py --src ... --check     # 쓰지 않고 대조만

읽는 시트  전략고객_세종파츠_raw  (SAP 오더라인 · KRW · 정가(USD) 열이 같이 있음)

하는 일
  1. orders.csv 에서 region=KOREA 행을 지우고 원자료의 캠페인 기간 행으로 다시 깖.
     캠페인 시작(D.campaigns 의 start) 이전 오더(1~3월)는 넣지 않음.
  2. D.campaigns 의 KR · Strategic Partner Program 과 cust_delta 를 다시 셈.
     전년은 baseline_data 에서 같은 달 · 같은 고객사(월 단위 — sync_cis_campaign.py 와 같은 이유).

금액 기준이 바뀜
  예전 행은 KRW 를 1,351.4 원/USD 로 나눈 값이었고, 같은 캠페인의 월별(mser)은 전사
  오더 원장의 USD(SAP 환산)였다 — 한 캠페인 안에서 5~8월이 $91,592 와 $83,876 으로
  갈렸음. 원자료의 정가(USD)가 전사 원장과 같은 값이라 그쪽으로 통일한다.

품번이 없는 행
  이 시트는 왼쪽 열(자재·CTR Code)이 잘려 있어 품번이 없다. 이미 들어 있던 5~8월
  225행은 일자·수량·KRW 단가로 원자료와 1:1 로 맞으므로 품번을 그대로 물려받고,
  새로 들어오는 달은 품번 칸을 비워 둔다(지어내지 않음). 그래서 오더 품목 수(s26)는
  품번이 있는 달까지만 센 값으로 남는다.
"""
import argparse, calendar, collections, csv, datetime, glob, json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSVF = os.path.join(ROOT, 'orders.csv')
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
SHEET = '전략고객_세종파츠_raw'
PROGRAM = 'Strategic Partner Program'
OLD_RATE = 1351.4            # 예전 행의 KRW→USD 환산율 (단가 대조용)
COLS = ['CTR Code', 'order date', 'region', 'country', 'promotion_category',
        'promotion_theme', 'product', 'sku', 'part_no', 'position', 'make_model',
        'qty', 'unit_price', 'amount', 'currency', 'target', 'sell_type',
        'customer', 'Customer_No']
FIX = {'region': 'KOREA', 'country': 'KOREA', 'promotion_category': PROGRAM,
       'promotion_theme': 'CHOICE_KIT', 'currency': 'USD', 'target': 'B2B', 'sell_type': 'SELL-IN'}


def d2s(v):
    return v.strftime('%Y-%m-%d') if isinstance(v, (datetime.datetime, datetime.date)) else str(v or '')[:10]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', required=True)
    ap.add_argument('--check', action='store_true')
    a = ap.parse_args()
    import openpyxl

    html = open(HTML, encoding='utf-8', newline='').read()
    mD = re.search(r'<script>const D = (\{.*?\});</script>', html, re.S)
    D = json.loads(mD.group(1))
    camp = next(c for c in D['campaigns'] if c.get('region') == 'KR' and c.get('program') == PROGRAM)
    start = camp['start']

    wb = openpyxl.load_workbook(a.src, read_only=True, data_only=True)
    if SHEET not in wb.sheetnames: sys.exit('%s 시트가 없음.' % SHEET)
    it = wb[SHEET].iter_rows(values_only=True)
    h = [str(x).strip() if x is not None else '' for x in next(it)]
    need = ('판매처', '판매처(명)', '자재(명)', '오더 수량', '단가', '정가(USD)', '생성일')
    miss = [k for k in need if k not in h]
    if miss: sys.exit('%s 에 없는 열: %s' % (SHEET, ' · '.join(miss)))
    I = {k: h.index(k) for k in need}
    raw, early = [], 0
    for r in it:
        if not r or r[I['생성일']] is None: continue
        d = d2s(r[I['생성일']])
        if d < start:
            early += 1; continue
        raw.append({'d': d, 'q': float(r[I['오더 수량']] or 0), 'krw': float(r[I['단가']] or 0),
                    'usd': float(r[I['정가(USD)']] or 0), 'product': str(r[I['자재(명)']] or '').strip(),
                    'cust': str(r[I['판매처(명)']] or '').strip(), 'no': str(r[I['판매처']] or '').strip()})
    wb.close()
    if not raw: sys.exit('캠페인 기간(%s~) 오더가 없음.' % start)

    old = list(csv.DictReader(open(CSVF, encoding='utf-8-sig', newline='')))
    keep = [r for r in old if r['region'] != 'KOREA']
    kr_old = [r for r in old if r['region'] == 'KOREA']
    # 예전 행의 품번을 물려받기 — 일자 · 수량 · KRW 단가(100원 단위)
    pool = collections.defaultdict(list)
    for r in kr_old:
        pool[(r['order date'][:10], int(float(r['qty'] or 0)),
              round(float(r['unit_price'] or 0) * OLD_RATE / 100))].append(r)
    new, inherit = [], 0
    for x in raw:
        k = (x['d'], int(x['q']), round(x['krw'] / 100))
        o = pool[k].pop() if pool.get(k) else None
        row = dict(FIX)
        row.update({'order date': x['d'], 'qty': int(x['q']) if x['q'] == int(x['q']) else x['q'],
                    'amount': round(x['usd'], 2), 'unit_price': round(x['usd'] / x['q'], 4) if x['q'] else 0,
                    'customer': x['cust'], 'Customer_No': x['no'], 'product': x['product'],
                    'CTR Code': '', 'sku': '', 'part_no': '', 'position': '', 'make_model': ''})
        if o:
            inherit += 1
            for c in ('CTR Code', 'sku', 'part_no', 'position', 'make_model'): row[c] = o[c]
            if o['product']: row['product'] = o['product']
        new.append(row)
    left = sum(len(v) for v in pool.values())

    mo = collections.Counter(); mn = collections.Counter()
    for r in kr_old: mo[r['order date'][:7]] += float(r['amount'] or 0)
    for r in new: mn[r['order date'][:7]] += r['amount']
    print('KOREA · %s — 원자료 %d행 (캠페인 시작 %s 이전 %d행은 제외)' % (new[0]['customer'], len(new), start, early))
    print('  행 %d → %d · 품번 물려받음 %d행 · 품번 없는 새 행 %d행 · 예전 행 중 원자료에 없는 것 %d행'
          % (len(kr_old), len(new), inherit, len(new) - inherit, left))
    for m in sorted(set(mo) | set(mn)):
        print('  %s  $%10s → $%10s' % (m, format(round(mo.get(m, 0)), ','), format(round(mn.get(m, 0)), ',')))
    print('  합계  $%s → $%s' % (format(round(sum(mo.values())), ','), format(round(sum(mn.values())), ',')))
    if left: sys.exit('예전 행 %d개가 원자료와 안 맞음 — 멈춤(품번이 사라지게 됨).' % left)

    # ── 캠페인 수치
    d0, d1 = min(r['order date'] for r in new), max(r['order date'] for r in new)
    w0 = (camp.get('wins') or [[d0, d1]])[0][0]
    M = []
    y, m = int(d0[:4]), int(d0[5:7])
    while '%d-%02d' % (y, m) <= d1[:7]:
        M.append('%d-%02d' % (y, m)); y, m = (y + 1, 1) if m == 12 else (y, m + 1)
    P = ['%d%s' % (int(x[:4]) - 1, x[4:]) for x in M]
    name = new[0]['customer']
    a25 = q25 = 0.0
    for f in sorted(glob.glob(os.path.join(ROOT, 'baseline_data', 'chunk_*.json'))):
        for r in json.load(open(f, encoding='utf-8')):
            if (r.get('order_date') or '')[:7] in P and (r.get('customer') or '').strip() == name:
                a25 += r.get('amount_usd') or 0; q25 += r.get('qty') or 0
    a26 = round(sum(r['amount'] for r in new), 2); a25 = round(a25, 2)
    q26 = int(sum(float(r['qty']) for r in new))
    ms = []
    for ym in M:
        dd = calendar.monthrange(int(ym[:4]), int(ym[5:7]))[1]
        lo = max(w0, '%s-01' % ym); hi = min(d1, '%s-%02d' % (ym, dd))
        obs = (datetime.date.fromisoformat(hi) - datetime.date.fromisoformat(lo)).days + 1
        ms.append({'m': ym, 'cur': round(mn.get(ym, 0.0), 1), 'prv': 0, 'yoy': None,
                   'days': max(obs, 0), 'mdays': dd})
    obsd = (datetime.date.fromisoformat(d1) - datetime.date.fromisoformat(w0)).days + 1
    yoy = (a26 - a25) / a25 * 100 if a25 else None
    print('  캠페인  당해 %s~%s · 전년 %s~%s(월 단위)' % (M[0], M[-1], P[0], P[-1]))
    print('    a25 $%s → $%s · a26 $%s → $%s · YoY %s → %s'
          % (format(round(camp['a25']), ','), format(round(a25), ','), format(round(camp['a26']), ','),
             format(round(a26), ','), '%.1f%%' % camp['yoy'] if camp.get('yoy') is not None else '–',
             '%.1f%%' % yoy if yoy is not None else '–'))
    camp.update(a25=a25, a26=a26, all25=a25, all26=a26, yoy=yoy, yoyA=yoy, q25=int(q25), q26=q26,
                o26=len({r['order date'] for r in new}), mser=ms, cut=d1, obs_end=d1, obs_days=obsd,
                progress=round(obsd / camp['days'] * 100, 1) if camp.get('days') else camp.get('progress'),
                wins=[[w0, d1]], mo_ord=round(mn.get(M[-1], 0.0)))
    for r in D.get('cust_delta', []):
        if r.get('region') == 'KR' and r.get('program') == PROGRAM and (r.get('name') or '').strip() == name:
            r['a25'], r['a26'] = a25, a26

    if a.check:
        print('(--check: 아무것도 쓰지 않음)'); return
    rows = keep + new
    rows.sort(key=lambda r: (str(r['order date'])[:10], str(r['promotion_category']), str(r['CTR Code'])))
    with open(CSVF, 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, fieldnames=COLS, extrasaction='ignore')
        w.writeheader(); w.writerows(rows)
    out = html[:mD.start(1)] + json.dumps(D, ensure_ascii=False, separators=(',', ':')) + html[mD.end(1):]
    open(HTML, 'w', encoding='utf-8', newline='').write(out)
    print('orders.csv 전체 %s행 · promo_dashboard_v10_6.html(D.campaigns KR) 갱신됨' % format(len(rows), ','))


if __name__ == '__main__':
    main()
