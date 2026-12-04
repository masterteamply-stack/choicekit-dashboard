#!/usr/bin/env python3
"""SteerStar 오더 미션 실적을 고객사별 오더 원장(xlsx)으로 갱신 — REFATRIX · BRABHAM · Kailos.

  python3 scripts/sync_steerstar_ledger.py --latam  "LATAM SteerStar 고객사 매출 달성 현황 (11월).xlsx"
  python3 scripts/sync_steerstar_ledger.py --kailos "2026 Choice Kit 통합.xlsx"
  (둘을 같이 줘도 됨 · --check 는 쓰지 않고 수치만)

왜 따로 있나
  const SS 의 실적은 SteerStar 2026 management.xlsx(sync_steerstar.py)가 원본인데,
  그 파일은 달마다 오지 않고 고객사별 원장이 먼저 온다. 여기서는 SS.rows 의
  got · rate · oser(월별)만 원장 값으로 바꾸고, 합계·넘긴 곳 수와 CD.mission 을
  sync_steerstar.py 와 같은 식으로 다시 맞춘다. 활동·메모·예산은 건드리지 않는다.
  management.xlsx 를 다시 돌리면 그 값으로 덮이므로, 그 파일이 이 원장보다
  옛것이면 이 스크립트를 한 번 더 돌린다.

읽는 것
  --latam   'LATAM SteerStar 고객사 분석' 시트의 진척도 표(2026 매출·목표)와
            '2026 REFATRIX' · '2026 BRABHAM' 오더라인. 라인 합이 표와 맞는지 대조함.
  --kailos  'Kailos_한국일본 확장' 시트 — 위쪽 월별 피벗과 아래 오더라인
            (SAP 차종 국적이 일본·한국인 줄만 담겨 있음). 라인 합이 피벗과 맞는지 대조함.
            'Kailos_SKU확장' 시트 — 품번별 첫 오더일. 연도별 신규 SKU 수.

Kailos 품번 분석(const KJK)은 여기서 다시 만들지 못한다
  신규·재전환·이탈을 가르려면 2024·2025 품번별 금액이 든 Kailos 원장이 있어야 하는데
  이 파일에는 2026 일본·한국 줄만 있다. 그래서 KJK 에는 official(공식 실적·기준일)과
  sku_new(연도별 신규 SKU 수)만 덧붙이고, 품번 분석 자체는 예전 기준일 그대로 둔다.
  화면은 두 기준일을 나눠 적는다.
"""
import argparse, collections, datetime, json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
SKUJ = os.path.join(ROOT, 'steerstar_sku.json')
LATAM = (('REFATRIX', 'REFATRIX'), ('BRABHAM', 'Brabham Imports Automotive LTDA'))
KAILOS = 'Kailos International'
KAILOS_SKU_TGT = 180          # SteerStar Plan 비고: "작년 168SKU, 올해 180SKU 달성시 $6,000"


def d2s(v):
    return v.strftime('%Y-%m-%d') if isinstance(v, (datetime.datetime, datetime.date)) else str(v or '')[:10]


def num(v):
    try: return float(v or 0)
    except (TypeError, ValueError): return 0.0


def lines_of(ws, hdr_row=None):
    """머리글에 'CTR Code' 와 '생성일' 이 있는 줄부터 오더라인을 읽는다.
    시트 치수가 100만 행으로 부풀어 있는 파일이 있어 빈 줄이 이어지면 멈춘다."""
    hdr, I, out, empty = None, None, [], 0
    for r in ws.iter_rows(values_only=True):
        if hdr is None:
            h = [str(x).strip() if x is not None else '' for x in r]
            if 'CTR Code' in h and '생성일' in h and '정가(USD)' in h:
                hdr = h; I = {k: h.index(k) for k in ('CTR Code', '생성일', '정가(USD)', '오더 수량')}
            continue
        if not r or r[I['CTR Code']] is None:
            empty += 1
            if empty > 300: break
            continue
        empty = 0
        out.append({'code': str(r[I['CTR Code']]).strip(), 'd': d2s(r[I['생성일']]),
                    'usd': num(r[I['정가(USD)']]), 'q': num(r[I['오더 수량']])})
    if hdr is None: sys.exit('%s 시트에서 오더라인 머리글을 찾지 못했음.' % ws.title)
    return out


def oser(lines, year, upto):
    m = collections.Counter()
    for x in lines:
        if x['d'][:4] == str(year): m[int(x['d'][5:7])] += x['usd']
    return [{'m': '%d월' % i, 'v': round(m.get(i, 0.0), 1)} for i in range(1, upto + 1)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--latam')
    ap.add_argument('--kailos')
    ap.add_argument('--check', action='store_true')
    a = ap.parse_args()
    if not (a.latam or a.kailos): sys.exit('--latam 이나 --kailos 중 하나는 줘야 함.')
    import openpyxl, warnings
    warnings.simplefilter('ignore')

    html = open(HTML, encoding='utf-8', newline='').read()
    mSS = re.search(r'<script>const SS = (\{.*?\});</script>', html, re.S)
    SS = json.loads(mSS.group(1))
    by = {r['name']: r for r in SS['rows']}
    upd = {}                       # name → (got, oser, cut, src)

    if a.latam:
        wb = openpyxl.load_workbook(a.latam, read_only=True, data_only=True)
        G = [list(r) for r in wb['LATAM SteerStar 고객사 분석'].iter_rows(max_row=14, values_only=True)]
        asof = next((d2s(r[4]) for r in G if r and str(r[0] or '').startswith('목표 매출')), '')
        tbl = {str(r[0]).split('(')[0].strip().upper(): (num(r[1]), num(r[2]))
               for r in G if r and r[0] and isinstance(r[1], (int, float)) and isinstance(r[2], (int, float))}
        for key, name in LATAM:
            if name not in by: sys.exit('const SS 에 %s 행이 없음.' % name)
            L = [x for x in lines_of(wb['2026 ' + key]) if x['d'][:4] == '2026']
            got = round(sum(x['usd'] for x in L), 2)
            cut = max(x['d'] for x in L)
            t = tbl.get(key)
            if not t: sys.exit('진척도 표에서 %s 를 찾지 못했음.' % key)
            if abs(t[0] - got) > 1: sys.exit('%s 라인 합 %s 가 진척도 표 %s 와 어긋남.' % (key, got, t[0]))
            if abs(t[1] - (by[name]['tgt'] or 0)) > 1:
                sys.exit('%s 목표가 다름 — 표 %s · 대시보드 %s' % (key, t[1], by[name]['tgt']))
            upto = max(int(cut[5:7]), int(asof[5:7]) - 1 if asof[:4] == '2026' else 12)
            upd[name] = (got, oser(L, 2026, upto), cut,
                         'LATAM SteerStar 고객사 매출 달성 현황 (기준일 %s)' % asof)
        wb.close()

    K_extra = None
    if a.kailos:
        wb = openpyxl.load_workbook(a.kailos, read_only=True, data_only=True)
        ws = wb['Kailos_한국일본 확장']
        piv = None
        for r in ws.iter_rows(max_row=14, values_only=True):
            if r and str(r[0] or '').strip() == '총합계': piv = num(r[1])
        L = lines_of(ws)
        got = round(sum(x['usd'] for x in L), 2)
        if piv is None or abs(piv - got) > 1: sys.exit('Kailos 라인 합 %s 가 피벗 총합계 %s 와 어긋남.' % (got, piv))
        cut = max(x['d'] for x in L)
        upd[KAILOS] = (got, oser(L, 2026, int(cut[5:7])), cut, '2026 Choice Kit 통합 · Kailos_한국일본 확장')
        first = collections.defaultdict(set)
        for r in wb['Kailos_SKU확장'].iter_rows(min_row=2, values_only=True):
            if r and r[0] and r[1]: first[d2s(r[1])[:4]].add(str(r[0]).strip())
        wb.close()
        K_extra = {'official': {'got': got, 'rate': round(got / by[KAILOS]['tgt'] * 100, 1), 'cut': cut,
                                'n_line': len(L), 'n_sku': len({x['code'] for x in L})},
                   'sku_new': {'by_year': {y: len(s) for y, s in sorted(first.items())},
                               'n26': len(first.get('2026', ())), 'tgt': KAILOS_SKU_TGT, 'cut': cut}}

    print('SteerStar 오더 미션 — 고객사 원장 반영')
    for name, (got, ser, cut, src) in upd.items():
        r = by[name]
        rate = round(got / r['tgt'] * 100, 1) if r['tgt'] else None
        print('  %-34s $%11s (%5.1f%%) → $%11s (%5.1f%%) · 원장 ~%s'
              % (name, format(round(r['got']), ','), r['rate'] or 0, format(round(got), ','), rate or 0, cut))
        r.update(got=round(got, 1), rate=rate, oser=ser, got_cut=cut, got_src=src)
    if K_extra:
        s = K_extra['sku_new']
        print('  Kailos 신규 SKU  %s · 2026 %d종 / 목표 %d종'
              % (' · '.join('%s %d' % kv for kv in s['by_year'].items()), s['n26'], s['tgt']))

    live = [r for r in SS['rows'] if not r['dropped']]
    scored = [r for r in live if r['tgt']]
    tg = round(sum(r['tgt'] or 0 for r in scored), 2); gt = round(sum(r['got'] or 0 for r in scored), 2)
    print('  합계 $%s / $%s = %s%% → %s%% · 넘긴 곳 %d → %d'
          % (format(round(gt), ','), format(round(tg), ','), SS['tot_rate'],
             round(gt / tg * 100, 1), SS['hit'], sum(1 for r in scored if (r['rate'] or 0) >= 100)))
    SS.update(tot_tgt=tg, tot_got=gt, tot_rate=round(gt / tg * 100, 1) if tg else None,
              hit=sum(1 for r in scored if (r['rate'] or 0) >= 100), n_scored=len(scored))

    J = lambda o: json.dumps(o, ensure_ascii=False, separators=(',', ':'))
    out = html[:mSS.start()] + '<script>const SS = ' + J(SS) + ';</script>' + html[mSS.end():]
    m2 = re.search(r'<script>const CD = (\{.*?\});</script>', out, re.S)
    CD = json.loads(m2.group(1))
    for c in CD['custs']:
        r = by.get(c.get('ss_name') or c['name'])
        if r and r['name'] in upd:
            c.setdefault('mission', {}).update(got=r['got'], rate=r['rate'])
    out = out[:m2.start()] + '<script>const CD = ' + J(CD) + ';</script>' + out[m2.end():]
    if K_extra:
        m3 = re.search(r'<script>const KJK = (\{.*?\});</script>', out, re.S)
        K = json.loads(m3.group(1)); K.update(K_extra)
        out = out[:m3.start()] + '<script>const KJK = ' + J(K) + ';</script>' + out[m3.end():]

    # const SSM · steerstar_missions.json 의 금액도 같은 값으로. sync_steerstar_missions.py 를
    # 인자 없이 다시 돌리면 Bauten·Retems 품번 줄(CIS export)이 빠진 채로 덮이므로 여기서
    # 해당 미션의 금액 칸만 직접 맞춘다.
    SSMJ = os.path.join(ROOT, 'steerstar_missions.json')

    def patch_ssm(S):
        for m in S.get('missions', []):
            r = by.get(m.get('cust'))
            if not r or r['name'] not in upd: continue
            was = m.get('got') or 0
            m['got'], m['rate'], m['got_cut'] = r['got'], r['rate'], r['got_cut']
            if abs((m.get('addable') or 0) - was) < 1: m['addable'] = r['got']
            if m.get('tot26'): m['share'] = round(r['got'] / m['tot26'] * 100, 1)
            if K_extra and m.get('key') == 'kailos': m['sku_new'] = K_extra['sku_new']
        return S
    m4 = re.search(r'<script>const SSM = (\{.*?\});</script>', out, re.S)
    if m4:
        out = out[:m4.start()] + '<script>const SSM = ' + J(patch_ssm(json.loads(m4.group(1)))) + ';</script>' + out[m4.end():]

    if a.check:
        print('변경 있음' if out != html else '변경 없음'); return
    if out != html: open(HTML, 'w', encoding='utf-8', newline='').write(out)
    if K_extra and os.path.exists(SKUJ):
        Kj = json.load(open(SKUJ, encoding='utf-8')); Kj.update(K_extra)
        json.dump(Kj, open(SKUJ, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    if os.path.exists(SSMJ):
        Sj = patch_ssm(json.load(open(SSMJ, encoding='utf-8')))
        json.dump(Sj, open(SSMJ, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('promo_dashboard_v10_6.html ' + ('갱신됨' if out != html else '변경 없음'))


if __name__ == '__main__':
    main()
