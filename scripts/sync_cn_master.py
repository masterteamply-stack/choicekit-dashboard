#!/usr/bin/env python3
"""중국차 오더 리포트 탭(p8) 데이터 — 오더 마스터 파일(Order_KV_{년}_Master.xlsx) 기준.

  python3 scripts/sync_cn_master.py --csv-dir <Master 시트를 CSV 로 뽑아 둔 폴더>
  python3 scripts/sync_cn_master.py --xlsx-dir <Order_KV_*_Master.xlsx 폴더>   # 느림(파일당 1~3분)

규칙(오더마스터_사용설명서):
  · F열 KV 중복 = 중복없음 만 씀
  · 거래 유형: 고객 직거래 + 고객 직거래(America 셀인과 같은 오더) = 실제 고객(typ 0),
    내부거래 (법인오더) = 내부거래(typ 1). 법인 셀인오더는 어느 기준에도 넣지 않음.
    → 탭의 토글: 내부거래 포함 = A(공장 기준·내부거래 포함), 미포함 = B(공장 기준·실제 고객만)
  · 금액 = 정가(USD), 품번 = BOM. ① 커버 = 중국차 커버 Y, ② 전용 = 공용유무 전용(ONLY),
    ③ 신규 = 2026 "신규 · 5월 이후 첫 오더" / 2021~2025 "신규 ({연도}년 첫 오더)"
  · 권역은 국가(명)·판매 구역(명)으로 나눔. CIS 와 러시아는 따로, 우크라이나·조지아는 유럽, 중국 고객은 CIS.
결과: cn_master.json 과 HTML 의 <script>const CNM = …</script>
"""
import argparse, csv, glob, json, os, re, sys, collections
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
OUT = os.path.join(ROOT, 'cn_master.json')
BOMLIST = os.path.join(ROOT, 'cn_bom_list.csv')
YEAR = 2026
REGIONS = ['CIS', 'LATAM', 'MENA', 'ASIA', 'EU', 'NA', 'RUS']
CUST_TYPES = {'고객 직거래', '고객 직거래 (America 셀인과 같은 오더)'}
INT_TYPE = '내부거래 (법인오더)'

ZONE = {  # 판매 구역(명) → 권역
    'russia': 'RUS', '러시아': 'RUS',
    'cis': 'CIS',
    'europe': 'EU', '유럽': 'EU',
    'middle east': 'MENA', '중동': 'MENA', 'africa': 'MENA', '아프리카': 'MENA', '중동·아프리카': 'MENA', '중동/아프리카': 'MENA',
    'asia': 'ASIA', '아시아': 'ASIA', 'sea': 'ASIA', '동남아': 'ASIA', '동남아시아': 'ASIA', 'oceania': 'ASIA', '오세아니아': 'ASIA',
    'others': 'ASIA', '기타': 'ASIA', 'asia pacific': 'ASIA', '아시아·태평양': 'ASIA', '아태': 'ASIA',
    'south america': 'LATAM', '남미': 'LATAM', '중남미': 'LATAM', 'latin america': 'LATAM', 'central america': 'LATAM', '중미': 'LATAM',
    'north america': 'NA', '북미': 'NA', '북아메리카': 'NA', '남아메리카': 'LATAM',
}
CTY = {  # 국가(명) 우선 규칙
    'ukraine': 'EU', '우크라이나': 'EU', 'georgia': 'EU', '조지아': 'EU',
    'china': 'CIS', '중국': 'CIS', '중국(가)': 'CIS', 'hong kong': 'CIS', '홍콩': 'CIS',
    'russian fed.': 'RUS', 'russia': 'RUS', '러시아': 'RUS', 'belarus': 'RUS', '벨라루스': 'RUS',
    'usa': 'NA', '미국': 'NA', 'canada': 'NA', '캐나다': 'NA',
    'mexico': 'LATAM', '멕시코': 'LATAM',
}
UNMAPPED = collections.Counter()

def region_of(cty, zone):
    c = (cty or '').strip().lower(); z = (zone or '').strip().lower()
    if c in CTY: return CTY[c]
    if z in ZONE: return ZONE[z]
    UNMAPPED[(cty, zone)] += 1
    return 'ASIA'

def money(v):
    try: return float(v or 0)
    except ValueError: return 0.0

def read_rows(args):
    files = []
    if args.csv_dir:
        files = sorted(glob.glob(os.path.join(args.csv_dir, 'master_*.csv')))
        for f in files:
            y = int(re.search(r'(\d{4})', os.path.basename(f)).group(1))
            with open(f, encoding='utf-8') as fo:
                for r in csv.DictReader(fo):
                    if r['중국차 커버'] != 'Y': continue
                    yield y, r
    else:
        import openpyxl
        files = sorted(glob.glob(os.path.join(args.xlsx_dir, 'Order_KV_*_Master.xlsx')))
        for f in files:
            y = int(re.search(r'(\d{4})', os.path.basename(f)).group(1))
            ws = openpyxl.load_workbook(f, read_only=True, data_only=True)['Master']
            it = ws.iter_rows(values_only=True); hdr = [('NEW' if isinstance(h, str) and h.endswith('신규 여부') else h) for h in next(it)]
            for row in it:
                if row[0] is None: continue
                r = {h: ('' if v is None else v) for h, v in zip(hdr, row)}
                if r.get('중국차 커버') != 'Y': continue
                yield y, r

def is_new(y, v):
    v = str(v or '')
    if y == YEAR: return v.startswith('신규 · 5월 이후')
    return v.startswith('신규 (')

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('--csv-dir'); ap.add_argument('--xlsx-dir'); ap.add_argument('--cut', default='2026-11-26')
    args = ap.parse_args()
    if not (args.csv_dir or args.xlsx_dir): ap.error('--csv-dir 또는 --xlsx-dir')
    # BOM 메타
    meta = {}
    with open(BOMLIST, encoding='utf-8') as fo:
        for r in csv.DictReader(fo): meta[r['bom']] = r
    # 차종·연식·부품 종류 — 종전 브랜드커버 자료(CTR Code 237개 기준, 옛 const CNINS 에서 떼어 둔 것)
    ins = json.load(open(os.path.join(ROOT, 'cn_veh_meta.json'), encoding='utf-8'))
    vehs = list(ins.get('vehs', [])); vehyear = list(ins.get('vehyear', []))
    # 옛 차종 목록은 세대(연식)별 행 — 'MG MG ZS 2017' 같은 브랜드 중복은 한 번만 남기고,
    # 연식을 뗀 모델 이름(models)을 따로 둬 차종 표는 모델로, 연식대 표는 세대로 셈
    def collapse(v):
        w = v.split()
        while len(w) > 2 and w[0].upper() == w[1].upper(): w = w[1:]
        return ' '.join(w)
    YR = re.compile(r'\s+(19|20)\d\d(\s*~\s*\d{2,4})?$')
    vehs = [collapse(v) for v in vehs]
    def norm(v, brand=''):
        u = YR.sub('', v.strip().upper())
        b = (brand or '').strip().upper()
        while b and u.startswith(b + ' '): u = u[len(b) + 1:]
        return re.sub(r'[^A-Z0-9]', '', u)
    models = []; midx = {}; vehmodel = []
    for v in vehs:
        nm = YR.sub('', v).strip(); k = re.sub(r'[^A-Z0-9]', '', nm.upper())
        if k not in midx: midx[k] = len(models); models.append(nm)
        vehmodel.append(midx[k])
    def veh_of(bom):
        r = meta.get(bom); out = []
        if r and r['ctr_code'] in ins.get('codeveh', {}): out = list(ins['codeveh'][r['ctr_code']])
        if r and r.get('model') and r['model'] not in ('', '-'):
            md, br = r['model'].strip(), r['brand'].strip()
            nm = md if md.upper().startswith(br.upper()) else f'{br} {md}'
            key = norm(md, br)
            # 같은 브랜드의 모델(연식 제외)과 맞으면 그 모델의 세대 전부를 붙임
            hit = [i for i, v in enumerate(vehs) if v.upper().startswith(br.upper()) and norm(v, br) == key] if key else []
            if not hit:
                k = re.sub(r'[^A-Z0-9]', '', nm.upper())
                if k in midx:
                    hit = [i for i, m in enumerate(vehmodel) if m == midx[k]]
                else:
                    midx[k] = len(models); models.append(nm); vehs.append(nm); vehyear.append(None); vehmodel.append(midx[k]); hit = [len(vehs) - 1]
            out += [i for i in hit if i not in out]
        return out
    boms = {}; bi = {}
    def bom_idx(b, only):
        if b not in bi:
            r = meta.get(b, {}); code = r.get('ctr_code', '')
            bi[b] = len(boms)
            boms[b] = [b, 1 if only else 0, (r.get('brand') or ins.get('cnbrand', {}).get(code) or '기타').upper(), r.get('model', ''), ins.get('part', {}).get(code, ''), 0, veh_of(b), set()]
        return bi[b]
    oc = collections.defaultdict(lambda: [0.0, 0]); custs = {}
    def cust_idx(n, ri, cty):
        key = (n, ri, cty)
        if key not in custs: custs[key] = len(custs)
        return custs[key]
    hist = collections.defaultdict(lambda: [0.0, 0.0, 0.0, 0]); hb = collections.defaultdict(lambda: [0.0, 0, 0])
    nlines = collections.Counter()
    for y, r in read_rows(args):
        if r['KV 중복'] != '중복없음': continue
        t = r['거래 유형']
        if t in CUST_TYPES: typ = 0
        elif t == INT_TYPE: typ = 1
        else: continue
        only = str(r['중국차 공용유무']).startswith('전용'); new = is_new(y, r['NEW'])
        usd = money(r['정가(USD)']); qty = int(money(r['오더 수량'])); mth = int(money(r['월']))
        reg = region_of(r['국가(명)'], r['판매 구역(명)']); ri = REGIONS.index(reg)
        b = r['BOM']; k = bom_idx(b, only)
        nlines[y] += 1
        if y == YEAR:
            if new: boms[b][5] = 1
            cc = str(r.get('CTR Code') or '').strip()
            if cc: boms[b][7].add(cc)
            ci = cust_idx(str(r['판매처(명)']).strip(), ri, str(r['국가(명)']).strip())
            o = oc[(k, ci, mth, typ)]; o[0] += usd; o[1] += qty
        else:
            h = hist[(y, ri, mth, typ)]; h[0] += usd; h[1] += usd if only else 0; h[2] += usd if new else 0; h[3] += qty
            x = hb[(y, k, ri, typ)]; x[0] += usd; x[1] += qty; x[2] = 1 if new else x[2]
    R = lambda v: round(v, 2)
    C = {
        '_readme': '중국차 오더 리포트(p8) · 오더 마스터(Order_KV_{년}_Master.xlsx) 기준. 재생성: python3 scripts/sync_cn_master.py --csv-dir|--xlsx-dir …',
        'src': 'Order_KV_2020~2026_Master.xlsx (KV 중복 제외 · 법인 셀인오더 제외)', 'cut': args.cut, 'y': YEAR,
        'months': [f'{m:02d}' for m in range(1, 12)], 'regions': REGIONS, 'catalog_m': 4, 'content_m': {'CIS': 11, 'LATAM': 11, 'MENA': 11},
        'typ': ['실제 고객', '내부거래 (법인오더)'],
        'boms': [boms[b][:7] + [', '.join(sorted(boms[b][7])) or meta.get(b, {}).get('ctr_code', ''), (meta.get(b, {}).get('common_brand') or '-').strip()] for b in sorted(boms, key=lambda b: bi[b])],   # [7] = 2026 오더의 CTR Code(들), 없으면 제품리스트 코드 · [8] = 제품리스트의 공용(COMMON) 브랜드, 전용이면 '-'
        'vehs': vehs, 'vehyear': vehyear, 'models': models, 'vehmodel': vehmodel,
        'custs': [[n, ri, cty] for (n, ri, cty) in sorted(custs, key=lambda k: custs[k])],
        'oc': [[k, ci, m, t, R(v[0]), v[1]] for (k, ci, m, t), v in sorted(oc.items())],
        'hist': [[y, ri, m, t, R(v[0]), R(v[1]), R(v[2]), v[3]] for (y, ri, m, t), v in sorted(hist.items())],
        'hb': [[y, k, ri, t, R(v[0]), v[1], v[2]] for (y, k, ri, t), v in sorted(hb.items())],
        'lines': dict(sorted(nlines.items())),
    }
    json.dump(C, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
    js = '<script>const CNM = ' + json.dumps(C, ensure_ascii=False, separators=(',', ':')) + ';</script>'
    s = open(HTML, encoding='utf-8').read()
    if '<script>const CNM = ' in s:
        s = re.sub(r'<script>const CNM = .*?;</script>', lambda _: js, s, count=1, flags=re.S)
    else:
        s = s.replace('<script>const CNP = ', js + '\n<script>const CNP = ', 1)
    open(HTML, 'w', encoding='utf-8').write(s)
    # 보고
    def tot(typs, pred):
        o = [0.0] * 12
        for (k, ci, m, t), v in oc.items():
            if t in typs and pred(C['boms'][k]): o[m] += v[0]
        return o
    for lab, typs in (('A 내부거래 포함', (0, 1)), ('B 실제 고객만', (0,))):
        for n, p in (('① 커버', lambda b: True), ('② 전용', lambda b: b[1] == 1), ('③ 신규', lambda b: b[5] == 1)):
            o = tot(typs, p); print(f'{lab} {n}: ' + ' '.join(f'{v/1000:7.1f}' for v in o[1:]) + f' | 합 {sum(o)/1000:,.1f}K')
    print('BOM', len(boms), 'custs', len(C['custs']), 'oc', len(C['oc']), 'hist', len(C['hist']), 'hb', len(C['hb']), 'lines', C['lines'], 'js', len(js))
    if UNMAPPED: print('권역 미매핑(→ASIA):', UNMAPPED.most_common(30))

if __name__ == '__main__':
    main()
