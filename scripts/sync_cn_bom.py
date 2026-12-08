#!/usr/bin/env python3
"""중국차 오더 — BOM 기준 원장(2026 Choice Kit 통합 파일)으로 통째로 다시 만듦.

  python3 scripts/sync_cn_bom.py --src "2026 Choice Kit ... .xlsx"
  python3 scripts/sync_cn_bom.py --src <파일> --check        # 쓰지 않고 수치만

읽는 시트
  중국차_2026_raw       2026 오더라인 (BOM · 중국전용 · 신규 SKU · 거래 구분 · 분석 포함)
  중국차_2026_오더분석  연도별(2020~2026) · 월별 집계 — 여기 값과 raw 재집계를 대조함

기준이 바뀐 것 (2026-12 부터)
  예전  브랜드커버 237개 CTR Code · 오더라인_2025 / 오더라인_2026 · 마감 2026-10-26
  지금  제품리스트 BOM 448개(자재코드 앞 7자리) · 중국전용 = 공용유무 ONLY 406개
        신규 SKU = 2020.9~2025 오더 이력이 없고 2026 첫 오더가 5월 이후인 BOM
  두 기준은 같은 달도 금액이 달라 섞어 쓰지 않는다. 이 스크립트가 중국차 블록
  네 곳(cn_promo.json · cn_summary.json · cn_sku_impact.json · const CNORD)을
  한 번에 같은 기준으로 갈아 끼운다.

전년이 없다
  이 파일에는 2025 오더라인이 없고 연도별 합계만 있다. 그래서 프로모션 줄의
  전년 동기·목표(전년 ×1.2)·품번별 증감은 비워 두고 noprev 로 표시한다.
  0 으로 적으면 '전년에 안 팔렸다'로 읽히기 때문. BOM 기준 2025 라인이 오면
  그때 채운다.

프로모션에 넣는 것 — 예전 규칙 그대로
  ① 커버 전체를 연관 오더에 더함(2026-12 결정) · 외부 고객 · 전 권역 · 5월 오더부터 · 기존 캠페인 오더와 겹치는 줄 제외
  러시아(CTR RUS LLC · 내부거래)는 RUS 로 떼고 우크라이나는 EU, 중국 본토 고객은 ASIA.
  아프리카 판매 구역은 MENA 로 묶는다(예전 원장도 토고를 MENA 에 두었음).
  세 권역에는 내부거래 법인이 없어 프로모션 수치는 전부 외부 고객이다.

돌린 뒤
  python3 scripts/sync_cn_promo.py       (const CNP · D.campaigns)
  python3 scripts/sync_cn_summary.py     (const CNSUM)
  python3 scripts/sync_sku_impact.py     (SKU 분석 블록)
  python3 scripts/sync_kpi_bridge.py     (campaign_kpi.json)
  python3 scripts/sync_asof.py
"""
import argparse, collections, datetime, json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
PROGRAM = 'Chinese Vehicle Promotion'
ZONE = {'남아메리카': 'LATAM', '중동': 'MENA', '아프리카': 'MENA', 'CIS': 'CIS', '러시아': 'RUS',
        '아시아': 'ASIA', '북아메리카': 'NA', '유럽': 'EU', '오세아니아': 'OC'}
CTY_REGION = {'RU': 'RUS', 'UA': 'EU', 'CN': 'ASIA'}
ORDER = ['CIS', 'RUS', 'ASIA', 'MENA', 'LATAM', 'NA', 'EU', 'OC']
KEEP = ('LATAM', 'MENA', 'CIS')
PUB = '2026-04'       # 카탈로그 배포 달
FROM = '2026-05'      # 오더 집계 시작 — 카탈로그가 나간 다음 달(5월 오더)부터 취합하기로 함
PLAN_DEFAULT = '4월 카탈로그 배포'
PLAN = {
    'LATAM': '4월 카탈로그 배포 · 10월 프로모션 콘텐츠 배포',
    'MENA':  '4월 카탈로그 배포 · 10월 프로모션 콘텐츠 배포',
    'CIS':   '4월 카탈로그 배포 · 11월 이메일·카탈로그 배포 완료',
    'RUS':   '4월 카탈로그 배포 · 법인 내부거래라 연관 오더에서 제외',
}
NEED = ('고객 참조일', '월', 'BOM', 'CTR Code', '자재', 'BRAND', 'MODEL', '중국전용', '신규 SKU', '판매처(명)', 'Cty',
        '국가(명)', '판매 구역(명)', '거래 구분', '분석 포함', '자재(명)', '오더 수량', '정가(USD)')


def part_of(name):
    s = re.sub(r'\s+ASSY$', '', str(name or '').strip().upper())
    s = re.sub(r'^LWR\s+', '', s)
    return {'BUSH AM': 'BUSH'}.get(s, s) or '(미지정)'


def read(src):
    import openpyxl
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    for sh in ('중국차_2026_raw', '중국차_2026_오더분석'):
        if sh not in wb.sheetnames: sys.exit('%s 시트가 없음.' % sh)
    it = wb['중국차_2026_raw'].iter_rows(values_only=True)
    h = [str(x).strip() if x is not None else '' for x in next(it)]
    miss = [k for k in NEED if k not in h]
    if miss: sys.exit('중국차_2026_raw 에 없는 열: ' + ' · '.join(miss))
    I = {k: h.index(k) for k in NEED}
    rows, skipped, nozone = [], 0, collections.Counter()
    for r in it:
        if not r or r[I['고객 참조일']] is None: continue
        if str(r[I['분석 포함']] or '').strip().upper() != 'Y':
            skipped += 1; continue
        d = r[I['고객 참조일']]
        d = d.strftime('%Y-%m-%d') if isinstance(d, (datetime.datetime, datetime.date)) else str(d)[:10]
        zone = str(r[I['판매 구역(명)']] or '').strip()
        cty = str(r[I['Cty']] or '').strip().upper()
        rg = CTY_REGION.get(cty) or ZONE.get(zone)
        if not rg:
            nozone[zone] += 1; continue
        rows.append({
            'd': d, 'mm': '%02d' % int(r[I['월']]), 'bom': str(r[I['BOM']] or '').strip(),
            'brand': str(r[I['BRAND']] or '').strip().upper(),
            'model': str(r[I['MODEL']] or '').strip(),
            'only': str(r[I['중국전용']] or '').strip().upper() == 'Y',
            'new': str(r[I['신규 SKU']] or '').strip().upper() == 'Y',
            'cust': str(r[I['판매처(명)']] or '').strip(), 'cty': cty,
            'ctry': str(r[I['국가(명)']] or '').strip(), 'rg': rg,
            'ext': str(r[I['거래 구분']] or '').strip() == '외부',
            'part': part_of(r[I['자재(명)']]),
            'code': str(r[I['CTR Code']] or '').strip(), 'mat': str(r[I['자재']] or '').strip(),
            'q': float(r[I['오더 수량']] or 0), 'usd': float(r[I['정가(USD)']] or 0)})
    G = [list(r) for r in wb['중국차_2026_오더분석'].iter_rows(values_only=True)]
    wb.close()
    if nozone: sys.exit('권역을 모르는 판매 구역: %s' % dict(nozone))
    return rows, skipped, G


def analysis(G):
    """오더분석 시트 — 연도별 표와 월별 표를 (구분, 기준) 으로 읽는다."""
    def block(title):
        s = next((i for i, r in enumerate(G) if r and str(r[0] or '').startswith(title)), -1)
        if s < 0: sys.exit("오더분석 시트에서 '%s' 표를 찾지 못했음." % title)
        hd = next(i for i in range(s, len(G)) if G[i] and str(G[i][0] or '').startswith('구분'))
        cols = [str(x) for x in G[hd][1:] if x is not None]
        out, grp = {}, None
        for r in G[hd + 1:]:
            k = str(r[0] or '').strip() if r else ''
            if not k: break
            if all(v is None for v in r[1:1 + len(cols)]):
                if k[0] in '0123456789' or k.startswith('정의'): break
                grp = k; continue
            out[(grp, k)] = [r[1 + j] for j in range(len(cols))]
        return cols, out
    ycols, yv = block('1.')
    mcols, mv = block('2.')
    return ycols, yv, mcols, mv


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', required=True)
    ap.add_argument('--check', action='store_true')
    a = ap.parse_args()

    rows, skipped, G = read(a.src)
    ycols, yv, mcols, mv = analysis(G)
    cut = max(r['d'] for r in rows)
    months = sorted({r['mm'] for r in rows})
    num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0

    # ── 0. 오더분석 시트와 대조 — 어긋나면 기준을 잘못 읽은 것이므로 멈춘다 ─────
    GRP = {'외부 고객': lambda r: r['ext'], '내부거래 (CTR 법인)': lambda r: not r['ext'],
           '통합 (외부 + 내부)': lambda r: True}
    BAS = [('①', lambda r: True), ('②', lambda r: r['only']), ('③', lambda r: r['new'])]
    bad = []
    for (g, k), vals in mv.items():
        f = GRP.get(g); b = next((p for t, p in BAS if k.startswith(t)), None)
        if not f or not b: continue
        for j, c in enumerate(mcols):
            m = re.match(r'^(\d+)월$', c)
            if not m: continue
            mine = sum(r['usd'] for r in rows if f(r) and b(r) and int(r['mm']) == int(m.group(1)))
            if abs(mine - num(vals[j])) > 1: bad.append((g, k, c, round(mine, 2), vals[j]))
    if bad:
        print('오더분석 시트와 raw 재집계가 어긋남 — 멈춤:')
        for x in bad[:12]: print('  ', x)
        sys.exit(1)
    n_cov = int(re.search(r'BOM (\d+)개', next(k for (_, k) in yv if k.startswith('①'))).group(1))
    n_only = int(re.search(r'ONLY (\d+)개', next(k for (_, k) in yv if k.startswith('②'))).group(1))
    y25 = ycols.index('2025')
    ext25_only = num(yv[('외부 고객', next(k for (g, k) in yv if g == '외부 고객' and k.startswith('②')))][y25])
    # 전년 참고값 — 이 원장에는 2025 오더라인이 없고 오더분석 시트의 '연도별' 표(연간 합계)만 있음.
    # 그래서 집계되는 것은 '2025 연간 vs 2026 누계'(외부 고객 · 빼기 전 커버 전체)까지고,
    # 월별·권역별 전년은 낼 수 없다. 화면은 이 값을 '참고'로만 보인다.
    def _yr(prefix, col):
        k = next(k for (g, k) in yv if g == '외부 고객' and k.startswith(prefix))
        return num(yv[('외부 고객', k)][ycols.index(col)])
    yoy_ref = {'scope': '외부 고객 · 연도별 합계(오더분석 시트)', 'm26': int(cut[5:7]),
               'y25': {'cover': round(_yr('①', '2025'), 2), 'only': round(_yr('②', '2025'), 2),
                       'sku': int(_yr('주문 SKU 수 · 커버', '2025')), 'sku_only': int(_yr('주문 SKU 수 · 중국', '2025')),
                       'cust': int(_yr('주문 고객사 수 · 커버', '2025'))},
               'y26': {'cover': round(_yr('①', '2026'), 2), 'only': round(_yr('②', '2026'), 2),
                       'sku': int(_yr('주문 SKU 수 · 커버', '2026')), 'sku_only': int(_yr('주문 SKU 수 · 중국', '2026')),
                       'cust': int(_yr('주문 고객사 수 · 커버', '2026'))}}
    print('  전년 참고(외부 · 연간): 커버 전체 $%s → $%s · 중국전용 $%s → $%s' % tuple(
        format(round(v), ',') for v in (yoy_ref['y25']['cover'], yoy_ref['y26']['cover'], yoy_ref['y25']['only'], yoy_ref['y26']['only'])))
    print('중국차 BOM 기준 · raw %d행 (분석 제외 %d행) · 원장 ~%s · 오더분석 시트와 월별 대조 일치'
          % (len(rows), skipped, cut))
    print('  커버 BOM %d개 · 중국전용 %d개' % (n_cov, n_only))

    # ── 1. cn_promo.json — 프로모션 연관 오더 ─────────────────────────────────────
    # 2026-12 에 기준을 바꿈: ② 중국전용만 → ① 커버 전체(BOM 448).
    #   · 외부 고객만 (CTR RUS · CTR EUROPE · CTR America 내부거래 제외)
    #   · 5월 오더부터 (카탈로그 배포 다음 달)
    #   · 기존 캠페인 오더 원장(orders.csv)과 고객·품번이 같은 줄은 뺌 — 같은 오더를 두 번 세지 않게
    # 권역은 외부 오더가 있는 곳 전부. 행의 cn* 칸이 이 '연관 오더 합산분'이고,
    # only* 는 ② 중국전용(참고), all* 은 겹침·내부거래를 빼기 전 커버 전체(참고)다.
    import csv
    cur = ['2026-%s' % m for m in months if '2026-%s' % m >= FROM]
    pre = ['%d%s' % (int(m[:4]) - 1, m[4:]) for m in cur]
    okeys = set()
    for o in csv.DictReader(open(os.path.join(ROOT, 'orders.csv'), encoding='utf-8-sig', newline='')):
        if (o.get('order date') or '')[:4] == '2026':
            okeys.add((o.get('sku'), o.get('customer'))); okeys.add((o.get('part_no'), o.get('customer')))
    dup = lambda r: (r['code'], r['cust']) in okeys or (r['mat'], r['cust']) in okeys
    promo = lambda r: r['ext'] and '2026-' + r['mm'] in cur and not dup(r)
    # 전년(2025) — scripts/sync_cn_prev.py 가 만든 cn_orders_2025.csv 가 있으면 같은 규칙으로 셈:
    # 외부 고객 · 같은 달(5~11월) · 2026 에서 뺀 것과 같은 고객·품번 줄 제외.
    PREV = os.path.join(ROOT, 'cn_orders_2025.csv'); prev = []
    if os.path.exists(PREV):
        for r in csv.DictReader(open(PREV, encoding='utf-8', newline='')):
            prev.append({'mm': r['date'][5:7], 'bom': r['bom'], 'mat': r['mat'], 'code': r['code'], 'only': r['only'] == 'Y',
                         'cust': r['cust'], 'ctry': r['ctry'], 'rg': r['rg'], 'ext': r['ext'] == 'Y',
                         'q': float(r['q'] or 0), 'usd': float(r['usd'] or 0)})
    HAS_PREV = bool(prev)
    pmm = {m[5:] for m in cur}
    promo_p = lambda r: r['ext'] and r['mm'] in pmm and not dup(r)
    u25 = set()
    prows, u26, u_only = [], set(), set()
    for reg in ORDER:
        d = {'region': reg, 'program': PROGRAM, 'publish': PUB, 'from': FROM, 'why': PLAN.get(reg, PLAN_DEFAULT),
             'cut': cut, 'months': cur, 'months_prev': pre, 'started': True}
        sel = [r for r in rows if r['rg'] == reg and '2026-' + r['mm'] in cur]
        for tag, f in (('cn', promo), ('only', lambda r: promo(r) and r['only']), ('all', lambda r: True)):
            s = [r for r in sel if f(r)]
            pos = [r for r in s if r['usd'] > 0]
            d[tag + '26'] = round(sum(r['usd'] for r in s), 2)
            d[tag + '26_q'] = int(sum(r['q'] for r in s))
            d[tag + '26_sku'] = len({r['bom'] for r in pos})
            d[tag + '26_cust'] = len({r['cust'] for r in pos})
            if tag == 'cn':
                d['countries'] = sorted({r['ctry'] for r in pos if r['ctry']})
                u26 |= {r['bom'] for r in pos}
            if tag == 'only': u_only |= {r['bom'] for r in pos}
            for k in ('25', '25_q', '25_sku', '25_cust'): d[tag + k] = 0
            if HAS_PREV:
                fp = {'cn': promo_p, 'only': lambda r: promo_p(r) and r['only'], 'all': lambda r: r['mm'] in pmm}[tag]
                sp = [r for r in prev if r['rg'] == reg and fp(r)]
                pp = [r for r in sp if r['usd'] > 0]
                d[tag + '25'] = round(sum(r['usd'] for r in sp), 2)
                d[tag + '25_q'] = int(sum(r['q'] for r in sp))
                d[tag + '25_sku'] = len({r['bom'] for r in pp})
                d[tag + '25_cust'] = len({r['cust'] for r in pp})
                if tag == 'cn': u25 |= {r['bom'] for r in pp}
        d['int26'] = round(sum(r['usd'] for r in sel if not r['ext']), 2)               # 내부거래 — 뺌
        d['dup26'] = round(sum(r['usd'] for r in sel if r['ext'] and dup(r)), 2)        # 기존 캠페인과 겹침 — 뺌
        d['mser'] = []
        for m in cur:
            s = [r for r in sel if promo(r) and '2026-' + r['mm'] == m]
            sp = [r for r in prev if r['rg'] == reg and promo_p(r) and r['mm'] == m[5:]]
            d['mser'].append({'m': m, 'cur': round(sum(r['usd'] for r in s), 2),
                              'sku': len({r['bom'] for r in s if r['usd'] > 0}),
                              'prv': round(sum(r['usd'] for r in sp), 2),
                              'sku_prv': len({r['bom'] for r in sp if r['usd'] > 0})})
        # ② 중국전용만의 월별 — 권역 론칭 효과는 중국 전용 품번에서 가장 또렷해 화면이 따로 씀
        d['mser_only'] = [{'m': m, 'cur': round(sum(r['usd'] for r in sel if promo(r) and r['only'] and '2026-' + r['mm'] == m), 2),
                           'prv': round(sum(r['usd'] for r in prev if r['rg'] == reg and promo_p(r) and r['only'] and r['mm'] == m[5:]), 2)}
                          for m in cur]
        d['started'] = d['cn26'] > 0
        prows.append(d)
        if HAS_PREV: print('  %-6s 전년 같은 구간 $%10s · %3d종 · 고객 %2d곳' % (reg, format(round(d['cn25']), ','), d['cn25_sku'], d['cn25_cust']))
        print('  %-6s 연관 오더 $%10s · %3d종 · 고객 %2d곳   (커버 전체 $%s − 내부 $%s − 겹침 $%s · 그중 중국전용 $%s)'
              % (reg, format(round(d['cn26']), ','), d['cn26_sku'], d['cn26_cust'], format(round(d['all26']), ','),
                 format(round(d['int26']), ','), format(round(d['dup26']), ','), format(round(d['only26']), ',')))
    tot = round(sum(d['cn26'] for d in prows), 2)
    print('  전 권역 연관 오더 합계 $%s · 전환 %d / %d종 (중국전용 %d / %d종)'
          % (format(round(tot), ','), len(u26), n_cov, len(u_only), n_only))
    overlap = {'n': sum(1 for r in rows if r['ext'] and '2026-' + r['mm'] in cur and dup(r)),
               'usd': round(sum(d['dup26'] for d in prows), 2), 'excluded': True,
               'who': ' · '.join('%s $%s' % (d['region'], format(round(d['dup26']), ',')) for d in prows if d['dup26'] > 0)}
    print('  기존 캠페인 오더와 고객·품번이 같아 뺀 줄 %d행 $%s (%s)'
          % (overlap['n'], format(round(overlap['usd']), ','), overlap['who']))
    CNP = {
        'union26': len(u26), 'union25': len(u25), 'overlap': overlap, 'union_only': len(u_only), 'only_bom': n_only,
        '_readme': 'Chinese Vehicle Promotion — 4월 카탈로그 배포 뒤 5월부터의 오더. cn26(연관 오더 합산분)은 ① 커버 전체 중 '
                   '외부 고객 · 기존 캠페인 오더와 겹치는 줄 제외. only26 은 그중 ② 중국전용, all26 은 빼기 전 커버 전체(참고). '
                   '재생성: python3 scripts/sync_cn_bom.py --src <xlsx>',
        '_basis': '① 커버 전체를 연관 오더로 집계함(2026-12 결정). 내부거래와 기존 캠페인 오더 겹침은 뺌.',
        'promo_basis': 'cover_ext',
        'src': '2026 Choice Kit 통합 · 중국차_2026_raw', 'cut': cut, 'tgt_sku': n_cov,
        'basis': 'BOM', 'cover_bom': n_cov, 'noprev': not HAS_PREV,
        'prev_note': ('전년 = 2025 전사 오더(SAP · CTR K)에서 같은 커버 BOM · 같은 달 · 외부 고객 · 같은 겹침 제외 규칙으로 셈. '
                      '커버 BOM 은 중국차 제품리스트 448개 그대로라 2025 연간 합계가 오더분석 시트와 일치함.') if HAS_PREV else
                     '전년 동기 미집계 — 이 원장에는 2025 오더라인이 없음 (BOM 기준 2025 는 연간 합계만 있음)',
        'prev_src': 'Order_K_2025 (SAP 전사 오더 · CTR K)' if HAS_PREV else '',
        'y25_ext_only': round(ext25_only, 2), 'yoy_ref': yoy_ref,
        'rows': prows}

    # ── 2. cn_summary.json — 통합(외부+내부), 위 월별 3기준 표와 같은 범위 ──────
    def mser(f, key):
        m = [0.0] * 12
        for r in rows:
            if f(r): m[int(r['mm']) - 1] += r[key]
        return [round(x, 2) for x in m]
    series = []
    for k, f in (('① 커버 전체', lambda r: True), ('② 중국전용', lambda r: r['only'])):
        for unit, key in (('금액 USD', 'usd'), ('수량', 'q')):
            m = mser(f, key)
            series.append({'k': '%s (%s)' % (k, unit), 'y': 2026, 'm': m, 'ytd': round(sum(m), 2)})

    def regtbl(f, with_new):
        g = collections.defaultdict(lambda: [0.0, 0.0, set(), set(), 0.0, set()])
        for r in rows:
            if not f(r): continue
            v = g[r['rg']]; v[0] += r['usd']; v[1] += r['q']
            if r['usd'] > 0:
                v[2].add(r['bom']); v[3].add(r['cust'])
                if r['new']: v[5].add(r['cust'])
            if r['new']: v[4] += r['usd']
        t = sum(v[0] for v in g.values()) or 1
        out = []
        for reg in ORDER:
            v = g.get(reg)
            if not v: continue
            d = {'k': reg, 'a26': round(v[0], 2), 'a25': None, 'q26': int(v[1]), 'sku': len(v[2]),
                 'cust': len(v[3]), 'cust25': None, 'share': round(v[0] / t * 100, 1),
                 'share25': None, 'yoy': None}
            if with_new: d['new26'] = round(v[4], 2); d['new_cust'] = len(v[5])
            out.append(d)
        return sorted(out, key=lambda x: -x['a26'])

    mg = collections.defaultdict(lambda: [0.0, 0.0, set(), set()])
    pg = collections.defaultdict(lambda: [0.0, 0.0, set()])
    for r in rows:
        v = mg[('%s %s' % (r['brand'], r['model'])).strip()]
        v[0] += r['usd']; v[1] += r['q']; v[2].add(r['bom']); v[3].add(r['part'])
        p = pg[r['part']]; p[0] += r['usd']; p[1] += r['q']
        if r['usd'] > 0: p[2].add(r['bom'])
    allusd = sum(r['usd'] for r in rows) or 1
    models = [{'k': k, 'a26': round(v[0], 2), 'q26': int(v[1]), 'parts': '%d종' % len(v[2]),
               'a25': None, 'yoy': None, 'plist': ' · '.join(sorted(v[3]))}
              for k, v in sorted(mg.items(), key=lambda x: -x[1][0])[:15]]
    parts = [{'k': k, 'a26': round(v[0], 2), 'share': round(v[0] / allusd * 100, 1), 'q26': int(v[1]),
              'sku': len(v[2]), 'a25': None, 'yoy': None}
             for k, v in sorted(pg.items(), key=lambda x: -x[1][0]) if v[0]]
    years = {'labels': ycols, 'rows': []}
    for (g, k), vals in yv.items():
        if k[:1] in '①②③':
            years['rows'].append({'g': g, 'k': re.sub(r'\s*\(.*$', '', k).strip(), 'v': [round(num(x), 2) for x in vals]})
    CNSUM = {
        '_readme': '중국차 오더 요약 — BOM 기준. 재생성: python3 scripts/sync_cn_bom.py --src <xlsx>',
        'src': '2026 Choice Kit 통합 · 중국차_2026_raw', 'basis': 'BOM', 'noprev': True,
        'series': series, 'regions': regtbl(lambda r: True, False),
        'regions_cn': regtbl(lambda r: r['only'], True),
        'models': models, 'parts': parts, 'years': years, 'cut_m': int(months[-1]), 'cut': cut,
        'note': '위 월별 3기준 표와 같은 자료임(외부 고객 + CTR 법인 내부거래). '
                'BOM 기준 2025 오더라인이 없어 월별·권역별 전년 대비는 비워 두고, 연도별 추이만 따로 둠.',
        'note_region': '러시아(RUS · CTR RUS LLC)·유럽(EU · CTR EUROPE)·북미 일부(CTR America)는 법인 내부거래임. '
                       '우크라이나는 유럽(EU), 중국 본토 고객은 ASIA, 아프리카는 MENA 에 넣었음.'}

    # ── 3. cn_sku_impact.json — 프로모션 범위(세 권역 · 중국전용 · 5월~)의 품번 단위 ─
    sel = [r for r in rows if promo(r)]
    amt = collections.defaultdict(float); cu = collections.defaultdict(set)
    rgn = collections.defaultdict(set); meta = {}; veh = collections.defaultdict(set)
    for r in sel:
        amt[r['bom']] += r['usd']; cu[r['bom']].add(r['cust']); rgn[r['bom']].add(r['rg'])
        meta.setdefault(r['bom'], (r['part'], r['brand'], r['new']))
        veh[r['bom']].add(('%s %s' % (r['brand'], r['model'])).strip())
    bef = collections.defaultdict(float)          # 전년 같은 구간 · 같은 규칙의 품번별 금액
    for r in prev:
        if promo_p(r): bef[r['bom']] += r['usd']
    items = []
    for k in sorted(amt):
        if amt[k] <= 0: continue
        kind = '신규' if meta[k][2] else '기존'
        items.append({'sku': k, 'part': meta[k][0], 'brand': meta[k][1], 'region': sorted(rgn[k]),
                      'before': round(bef.get(k, 0.0), 2), 'after': round(amt[k], 2),
                      'inc': round(amt[k] - bef.get(k, 0.0), 2),
                      'cust': len(cu[k]), 'kind': kind})
    tb = round(sum(v for v in bef.values()), 2)   # 올해 오더가 없는 품번의 전년분도 포함한 전년 합계
    byk = collections.defaultdict(list)
    for x in items: byk[x['kind']].append(x)
    for v in byk.values(): v.sort(key=lambda x: -x['after'])
    ta = round(sum(x['after'] for x in items), 2)
    if abs(ta - tot) > 1: sys.exit('품번 합계 %s 가 프로모션 합계 %s 와 어긋남.' % (ta, tot))

    def roll(keyf, multi=False):
        g = collections.defaultdict(lambda: {'n': 0, 'new': 0, 'before': 0.0, 'after': 0.0})
        for x in items:
            for k in (keyf(x) if multi else [keyf(x)]) or ['(미지정)']:
                v = g[k]; v['n'] += 1; v['after'] += x['after']; v['before'] += x['before']
                if x['kind'] == '신규': v['new'] += 1
        return sorted([{'k': k, 'n': v['n'], 'new': v['new'], 'before': round(v['before'], 2),
                        'after': round(v['after'], 2),
                        'yoy': round((v['after'] - v['before']) / v['before'] * 100, 1) if v['before'] > 0 else None}
                       for k, v in g.items()],
                      key=lambda x: -x['after'])

    def rollby(keyf):
        g = collections.defaultdict(lambda: collections.defaultdict(lambda: [0.0, 0]))
        for r in sel:
            for k in keyf(r): c = g[r['rg']][k]; c[0] += r['usd']
        for r in {(r['rg'], k, r['bom']) for r in sel for k in keyf(r)}: g[r[0]][r[1]][1] += 1
        return {rg: [{'k': k, 'amt': round(v[0], 2), 'n': v[1]}
                     for k, v in sorted(d.items(), key=lambda y: -y[1][0])[:5] if v[0] > 0]
                for rg, d in g.items()}
    # 권역별 · 권역 안의 브랜드/부품군별 — 그 권역에서 난 금액만 셈(전년도 같은 권역).
    # 예전에는 품번의 전 권역 합계를 걸친 권역마다 통째로 넣어, 공용 품번이 많은 커버 전체 기준에서는
    # 권역마다 금액이 거의 같게($1M 안팎) 나왔다.
    brand_of = {}
    for r in rows: brand_of.setdefault(r['bom'], r['brand'])
    LIST = os.path.join(ROOT, 'cn_bom_list.csv')
    if os.path.exists(LIST):
        for r in csv.DictReader(open(LIST, encoding='utf-8', newline='')): brand_of.setdefault(r['bom'], (r['brand'] or '').upper())
    part_of_bom = {}
    for r in rows: part_of_bom.setdefault(r['bom'], r['part'])
    psel = [r for r in prev if promo_p(r)]
    newset = {x['sku'] for x in items if x['kind'] == '신규'}

    def rg_roll(keyf, keyp):
        out = {}
        for rg in {r['rg'] for r in sel} | {r['rg'] for r in psel}:
            g = collections.defaultdict(lambda: {'a': 0.0, 'b': 0.0, 's': set()})
            for r in sel:
                if r['rg'] == rg: v = g[keyf(r)]; v['a'] += r['usd']; v['s'].add(r['bom'])
            for r in psel:
                if r['rg'] == rg: g[keyp(r)]['b'] += r['usd']
            out[rg] = sorted([{'k': k or '(미지정)', 'n': len(v['s']), 'new': len(v['s'] & newset),
                               'before': round(v['b'], 2), 'after': round(v['a'], 2),
                               'yoy': round((v['a'] - v['b']) / v['b'] * 100, 1) if v['b'] > 0 else None}
                              for k, v in g.items() if v['a'] > 0 or v['b'] > 0], key=lambda x: -x['after'])
        return out
    _one = rg_roll(lambda r: '', lambda r: '')
    by_region = sorted([dict(v[0], k=rg) for rg, v in _one.items() if v and v[0]['after'] > 0], key=lambda x: -x['after'])
    SKU = {
        'src': '2026 Choice Kit 통합 · 중국차_2026_raw',
        'basis': '① 커버 전체 BOM · 외부 고객 · 기존 캠페인 겹침 제외 · 정가(USD) · %s-01 ~ %s · 전년은 2025 같은 달(신규 = 2025 까지 오더 이력이 없던 BOM)' % (FROM, cut),
        'rule': 'RUS 제외 · 우크라이나는 EU · 중국 본토는 ASIA · LATAM·MENA·CIS 만',
        'cut': cut, 'start': FROM + '-01', 'regions': [d['region'] for d in prows if d['cn26'] > 0], 'noprev': not HAS_PREV,
        'before': tb, 'after': ta, 'inc': round(ta - tb, 2), 'yoy': round((ta - tb) / tb * 100, 1) if tb > 0 else None,
        'conv': len(items), 'conv_prev': len(u25), 'cust': len({c for x in items for c in cu[x['sku']]}),
        'cls': {k: len(v) for k, v in byk.items()},
        'new_amt': round(sum(x['after'] for x in byk['신규'])), 'up_amt': 0, 'dn_amt': 0,
        'top': {k: v[:10] for k, v in byk.items()}, 'items': items,
        'by_brand': roll(lambda x: x['brand'] or '(미지정)'),
        'by_region': by_region,
        'brand_full_by_region': rg_roll(lambda r: r['brand'] or '(미지정)', lambda r: brand_of.get(r['bom'], '(미지정)')),
        'part_full_by_region': rg_roll(lambda r: r['part'], lambda r: part_of_bom.get(r['bom'], r.get('part') or '(미지정)')),
        'by_part': roll(lambda x: x['part'] or '(미지정)'),
        'veh_by_region': rollby(lambda r: [('%s %s' % (r['brand'], r['model'])).strip()]),
        'part_by_region': rollby(lambda r: [r['part']]),
        'brand_by_region': rollby(lambda r: [r['brand'] or '(미지정)']),
        'veh_mapped': len(items)}
    print('  품번 단위 %d종 — 신규 %d종 $%s · 기존 %d종'
          % (len(items), len(byk['신규']), format(SKU['new_amt'], ','), len(byk['기존'])))

    # ── 4. const CNORD — 중국차 오더 리포트의 월별 3기준 표 (BOM × 월 × 권역) ────
    per = collections.defaultdict(float); bm = {}
    for r in rows:
        per[(r['bom'], r['rg'], r['mm'])] += r['usd']
        bm.setdefault(r['bom'], r)
    citems = []
    for b in sorted(bm):
        g = {}
        for (bb, rg, mm), v in per.items():
            if bb == b and v: g.setdefault(rg, {})[mm] = round(v, 2)
        for rg in g: g[rg] = {k: g[rg][k] for k in sorted(g[rg])}
        r = bm[b]
        citems.append([b, 1 if r['only'] else 0, 1 if r['new'] else 0, r['brand'],
                       'ONLY' if r['only'] else 'COMMON', g])
    CN = {'months': months, 'regions': [x for x in ORDER if any(r['rg'] == x for r in rows)],
          'items': citems, 'src_lines': '2026 Choice Kit 통합 · 중국차_2026_raw',
          'basis': 'BOM', 'cover_bom': n_cov, 'only_bom': n_only, 'cut': cut}
    html = open(HTML, encoding='utf-8', newline='').read()
    mC = re.search(r'const CNORD=(\{.*?\});\n', html, re.S)
    if not mC: sys.exit('CNORD 블록을 찾지 못했음.')
    out = (html[:mC.start()] + 'const CNORD=' + json.dumps(CN, ensure_ascii=False, separators=(',', ':'))
           + ';\n' + html[mC.end():])
    print('  CNORD BOM %d개 · 월 %s~%s · 권역 %s' % (len(citems), months[0], months[-1], ' '.join(CN['regions'])))

    if a.check:
        print('(--check: 아무것도 쓰지 않음)'); return
    for name, obj in (('cn_promo.json', CNP), ('cn_summary.json', CNSUM), ('cn_sku_impact.json', SKU)):
        json.dump(obj, open(os.path.join(ROOT, name), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    if out != html: open(HTML, 'w', encoding='utf-8', newline='').write(out)
    print('cn_promo.json · cn_summary.json · cn_sku_impact.json · const CNORD 갱신됨')
    print('이어서: sync_cn_promo.py → sync_cn_summary.py → sync_sku_impact.py → sync_kpi_bridge.py → sync_asof.py')


if __name__ == '__main__':
    main()
