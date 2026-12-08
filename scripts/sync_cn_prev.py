#!/usr/bin/env python3
"""중국차 전년(2025) 오더라인 → cn_orders_2025.csv (커버 BOM 줄만 추린 작은 원장).

  python3 scripts/sync_cn_prev.py --orders <Order_K_2025.XLSX | 미리 뽑은 csv> --src <2026 Choice Kit 통합.xlsx>
  그 다음 python3 scripts/sync_cn_bom.py --src <같은 xlsx>   (cn_orders_2025.csv 가 있으면 전년을 같이 셈)

왜 따로 두나
  2025 전사 오더(SAP · CTR K)는 22만 줄 · 80MB 라 매번 읽기엔 무겁다. 중국차 커버 BOM 에 걸리는 줄만
  한 번 추려 저장소에 두면 sync_cn_bom.py 가 2026 과 똑같은 규칙으로 전년을 낸다.
규칙 (2026 raw 와 같게)
  BOM = 자재코드 앞 7자리 · 금액 = List price (USD) · 날짜 = Customer Ref. Date
  권역 = Sales District(Name) → 권역, 단 RU→RUS · UA→EU · CN→ASIA
  내부거래 = 판매처 이름이 'CTR ' 로 시작(CTR RUS · CTR EUROPE · CTR America)
BOM 목록
  cn_bom_list.csv — 「중국차_제품리스트.xlsx」(448개 · ONLY 406 · COMMON 42)를 그대로 옮긴 것.
  이 목록으로 추리면 오더분석 시트의 2025 연간 합계(외부·내부 · 금액·종수)와 정확히 맞는다.
한계
  · CTR K 오더만 있다(2026 raw 는 CTR VINA 도 포함)."""
import argparse, collections, csv, datetime, importlib.util, os, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, 'cn_orders_2025.csv')
DIST = {'South America': 'LATAM', 'Middle East': 'MENA', 'Africa': 'MENA', 'CIS': 'CIS', 'Russia': 'RUS',
        'Asia': 'ASIA', 'North America': 'NA', 'Europe': 'EU', 'Oceania': 'OC'}
NEED = ('Material', 'CTR Code', 'Sold-to party(Name)', 'Material(Name)', 'Order Quantity', 'List price (USD)',
        'Customer Ref. Date', 'Country', 'Country(Name)', 'Sales District(Name)')


def lines(path):
    if path.lower().endswith('.csv'):
        yield from csv.DictReader(open(path, encoding='utf-8-sig', newline='')); return
    import openpyxl
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    it = ws.iter_rows(values_only=True)
    h = [str(x).strip() if x is not None else '' for x in next(it)]
    miss = [k for k in NEED if k not in h]
    if miss: sys.exit('오더 파일에 없는 열: ' + ' · '.join(miss))
    ix = {k: h.index(k) for k in NEED}
    for r in it:
        if not r or r[ix['Material']] is None: continue
        d = {k: r[i] for k, i in ix.items()}
        v = d['Customer Ref. Date']
        d['Customer Ref. Date'] = v.strftime('%Y-%m-%d') if isinstance(v, (datetime.datetime, datetime.date)) else str(v or '')[:10]
        yield d


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--orders', required=True); ap.add_argument('--src', required=True)
    ap.add_argument('--check', action='store_true')
    a = ap.parse_args()
    spec = importlib.util.spec_from_file_location('cnbom', os.path.join(ROOT, 'scripts', 'sync_cn_bom.py'))
    B = importlib.util.module_from_spec(spec); spec.loader.exec_module(B)
    rows26, _, G = B.read(a.src)
    # 커버 BOM 과 중국전용 여부는 제품리스트(cn_bom_list.csv)에서 — 2025 에만 팔린 BOM 도 빠지지 않게
    only = {r['bom']: r['scope'].upper() == 'ONLY'
            for r in csv.DictReader(open(os.path.join(ROOT, 'cn_bom_list.csv'), encoding='utf-8', newline=''))}
    bad = [r['bom'] for r in rows26 if r['bom'] not in only or only[r['bom']] != r['only']]
    if bad: sys.exit('2026 raw 와 제품리스트가 어긋남: %s' % sorted(set(bad))[:10])
    out, nozone = [], collections.Counter()
    for r in lines(a.orders):
        bom = str(r['Material'] or '')[:7]
        if bom not in only or not str(r['Customer Ref. Date']).startswith('2025-'): continue
        cty = str(r['Country'] or '').strip().upper()
        rg = B.CTY_REGION.get(cty) or DIST.get(str(r['Sales District(Name)'] or '').strip())
        if not rg: nozone[r['Sales District(Name)']] += 1; continue
        cust = str(r['Sold-to party(Name)'] or '').strip()
        out.append([r['Customer Ref. Date'], bom, str(r['Material']).strip(), str(r['CTR Code'] or '').strip(),
                    'Y' if only[bom] else 'N', cust, cty, str(r['Country(Name)'] or '').strip(), rg,
                    'N' if cust.upper().startswith('CTR ') else 'Y',
                    B.part_of(r['Material(Name)']), int(float(r['Order Quantity'] or 0)), round(float(r['List price (USD)'] or 0), 2)])
    if nozone: sys.exit('권역을 모르는 Sales District: %s' % dict(nozone))
    out.sort()
    ext = sum(x[-1] for x in out if x[9] == 'Y'); inn = sum(x[-1] for x in out if x[9] == 'N')
    ycols, yv, _, _ = B.analysis(G)
    ref = {g: float(v[ycols.index('2025')] or 0) for (g, k), v in yv.items() if k.startswith('①')}
    print('2025 커버 BOM 줄 %d행 · BOM %d종 · 외부 $%s · 내부 $%s' % (len(out), len({x[1] for x in out}), format(round(ext), ','), format(round(inn), ',')))
    for g, mine in (('외부 고객', ext), ('내부거래 (CTR 법인)', inn)):
        if ref.get(g): print('  오더분석 시트 2025 %s $%s 의 %.1f%%' % (g, format(round(ref[g]), ','), mine / ref[g] * 100))
    if a.check: print('(--check: 아무것도 쓰지 않음)'); return
    with open(OUT, 'w', encoding='utf-8', newline='') as f:
        w = csv.writer(f)
        w.writerow(['date', 'bom', 'mat', 'code', 'only', 'cust', 'cty', 'ctry', 'rg', 'ext', 'part', 'q', 'usd'])
        w.writerows(out)
    print('cn_orders_2025.csv 갱신됨')

if __name__ == '__main__': main()
