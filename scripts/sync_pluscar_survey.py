#!/usr/bin/env python3
"""PLUSCAR O2O 설문(파라과이) 응답 원본 → pluscar_survey.json → const PLSV (설문 인사이트 탭 p9).

  python3 scripts/sync_pluscar_survey.py --end <E_…응답.xlsx> --staff <S_…응답.xlsx>
  python3 scripts/sync_pluscar_survey.py            # pluscar_survey.json 을 HTML 에 반영만
  python3 scripts/sync_pluscar_survey.py ... --check

구글 설문 응답 시트 두 장이 원본임.
  E… = End-User(구매 고객) 설문 · S… = PLUSCAR 직원 설문
문항은 머리글의 번호(A1, B-2 …)로 찾고, 복수선택은 보기 목록으로 잘라 셈
(보기 자체에 쉼표가 든 것이 있어 단순 split 은 안 됨). 보기에 없는 서술형 답은 '기타(직접 기재)'.
비율 = 그 문항 응답자 수 대비 %. 이름·연락처·영수증 번호 칸은 읽지 않음.
"""
import json, os, re, sys, collections

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
HTML = os.path.join(ROOT, 'promo_dashboard_v10_6.html')
OUT = os.path.join(ROOT, 'pluscar_survey.json')

KO_MON = ['1월', '2월', '3월', '4월', '5월', '6월', '7월', '8월', '9월', '10월', '11월', '12월']
OTHER = '기타 (직접 기재)'


def qkey(h):
    """머리글 → 문항 키. 'A-2. …' / '  A4. …' → 'A2'. 번호가 없으면 None."""
    m = re.match(r'\s*([A-E])-?(\d)\s*\.', str(h or ''))
    return (m.group(1) + m.group(2)) if m else None


def read(path):
    import openpyxl
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).worksheets[0]
    rows = [r for r in ws.iter_rows(values_only=True)]
    hdr = rows[0]
    cols = {}
    for i, h in enumerate(hdr):
        k = qkey(h)
        if k and k not in cols: cols[k] = i
        elif '¿Está de acuerdo' in str(h or ''): cols['consent'] = i
    data = [r for r in rows[1:] if r and r[0] is not None and hasattr(r[0], 'year')]
    return cols, data


def cell(r, i):
    if i is None or i >= len(r): return ''
    v = r[i]
    if v is None: return ''
    if isinstance(v, float) and v.is_integer(): v = int(v)   # '555' 브랜드가 숫자로 읽힘
    return str(v).strip()


def split_multi(v, options):
    """보기 목록(긴 것부터)으로 잘라 냄. 남는 조각은 '기타'."""
    if not v: return []
    s = ' ' + v + ' '
    found = []
    for o in sorted(options, key=len, reverse=True):
        idx = s.lower().find(o.lower())
        if idx >= 0:
            found.append(o)
            s = s[:idx] + ' ' + s[idx + len(o):]
    rest = [x.strip(' .') for x in s.split(',') if x.strip(' .')]
    if rest: found.append(OTHER)
    return found


def dist(items_per_resp, label_map, n=None, keep_other=True, min_c=1):
    """응답자별 보기 목록 → [{l, p, c}] (비율 내림차순). n = 문항 응답자 수."""
    n = n if n is not None else len([x for x in items_per_resp if x])
    c = collections.Counter()
    for items in items_per_resp:
        for it in set(items):
            c[label_map.get(it, it) if label_map else it] += 1
    rows = [{'l': k, 'c': v, 'p': round(v / n * 100) if n else 0} for k, v in c.items() if v >= min_c]
    rows.sort(key=lambda d: (-d['c'], d['l']))
    if not keep_other: rows = [d for d in rows if d['l'] != OTHER]
    return rows, n


def months(data):
    c = collections.Counter(r[0].month for r in data)
    return [{'m': KO_MON[m - 1], 'v': c[m]} for m in sorted(c)]


def themes(texts, rules, none_words):
    """서술형 답 → 주제 태깅(한 답에 여러 주제 가능). none_words 에 걸리면 '의견 없음'."""
    out = []
    for t in texts:
        tl = (t or '').lower().strip()
        if not tl: out.append([]); continue
        if any(re.fullmatch(w, tl.strip(' .!')) for w in none_words): out.append(['의견 없음']); continue
        tags = [lab for lab, pat in rules if re.search(pat, tl)]
        out.append(tags or ['기타'])
    return out


# ───────── End-User (E) ─────────
E_WHO = {'Dueño o encargado de un taller de reparación': '정비소 운영자·관리자',
         'Dueño de un vehículo que compra repuestos para su propio vehículo': '차량 소유주 (본인 차량용 구매)',
         'Persona que compra repuestos para el vehículo de otra persona': '타인 차량용 구매자 (도매·대리 구매)',
         'Mecánico / técnico': '정비사·기술자',
         'Casa de Repuestos': '부품점', 'Encargado de compras de repuestos': '부품 구매 담당자'}
E_INTENT = {'Sí, vine específicamente con la intención de comprar CTR': 'CTR을 사려고 방문',
            'Ya conocía CTR, pero todavía no había decidido qué marca comprar': 'CTR은 알았지만 브랜드 미정',
            'Empecé a considerar CTR después de visitar la tienda': '매장 방문 후 CTR 고려 시작',
            'No conocía CTR antes de visitar la tienda': '방문 전 CTR 몰랐음'}
E_REASON = {'Ya conocía CTR y confiaba en la marca': '이미 알고 신뢰하던 브랜드',
            'Calidad / durabilidad del producto': '품질·내구성', 'Precio': '가격',
            'Recomendación del vendedor de la tienda': '매장 직원 추천',
            'Experiencia de CTR como proveedor de equipo original (OE)': 'OE 공급 경험',
            'Compatibilidad y ajuste correctos para mi vehículo': '내 차에 맞는 적합성',
            'El repuesto estaba disponible en stock': '재고가 있어서', 'Garantía': '보증',
            'País de fabricación': '제조 국가', 'Promoción / evento': '프로모션·이벤트',
            'Recomendación de mi mecánico': '정비사 추천'}
E_INFL = {'Yo mismo(a) tomo la decisión': '내가 직접 결정', 'El vendedor de la tienda de repuestos': '부품점 직원',
          'Mi mecánico': '내 정비사', 'El propietario o encargado del taller mecánico': '정비소 운영자',
          'Amigos / familiares': '지인·가족'}
E_FACTOR = {'Durabilidad / vida útil del producto': '내구성·수명', 'Precio': '가격', 'Disponibilidad': '재고·가용성',
            'Reputación de la marca': '브랜드 평판', 'Experiencia como proveedor de equipo original (OE)': 'OE 공급 경험',
            'País de fabricación': '제조 국가', 'Garantía y facilidad para realizar reclamos': '보증·클레임 편의',
            'Recomendación del vendedor': '매장 직원 추천', 'Recomendación del mecánico': '정비사 추천'}
E_TIER = {'Gama premium — la calidad es mi principal prioridad, independientemente del precio': '프리미엄 (가격 무관 품질 우선)',
          'Gama media-alta — la calidad es más importante que el precio': '중상급 (품질 > 가격)',
          'Gama media — equilibrio entre precio y calidad': '중급 (가격·품질 균형)',
          'Gama económica — el precio es lo más importante': '저가 (가격 우선)'}
E_FAM = {'Ya había comprado productos CTR anteriormente': '전에 CTR 구매한 적 있음',
         'Conocía bien CTR pero nunca lo había comprado': '잘 알지만 구매 경험 없음',
         'Había oído hablar de CTR, pero sabía poco sobre la marca': '들어는 봤지만 잘 몰랐음',
         'No conocía CTR': 'CTR 몰랐음'}
E_HEARD = {'Por un vendedor de PLUSCAR': 'PLUSCAR 직원', 'Por un amigo, familiar o colega': '지인·가족·동료',
           'Por mi mecánico': '내 정비사', 'Redes sociales': 'SNS', 'Internet / búsqueda en línea': '인터넷 검색',
           'Publicidad': '광고'}
E_PRICE = {'Mucho más alto': '훨씬 비쌈', 'Un poco más alto': '조금 비쌈', 'Aproximadamente igual': '비슷함',
           'Un poco más bajo': '조금 쌈', 'Mucho más bajo': '훨씬 쌈', 'No comparé precios': '비교 안 함'}
E_REP = {'Muy probable': '매우 높음', 'Probable': '높음', 'Neutral': '보통', 'Poco probable': '낮음',
         'Muy poco probable': '매우 낮음'}
E_AGAIN = {'Un precio más competitivo': '더 경쟁력 있는 가격',
           'Mayor disponibilidad de productos en PLUSCAR': 'PLUSCAR 내 재고 확대',
           'Mayor cobertura para más modelos de vehículos': '더 많은 차종 커버리지',
           'Promociones o descuentos': '프로모션·할인',
           'Más información que demuestre la calidad y durabilidad de los productos': '품질·내구성 입증 정보',
           'Más información sobre la experiencia de CTR como fabricante de equipo original (OE)': 'OE 제조 경험 정보',
           'Una garantía más amplia o con condiciones más claras': '더 넓고 명확한 보증',
           'Mayor conocimiento y reconocimiento de la marca CTR': 'CTR 브랜드 인지도',
           'Acceso más fácil a información sobre aplicaciones vehiculares': '적용 차종 정보 접근성',
           'Recomendación de mi mecánico': '정비사 추천'}
E_TRUST = {'Experiencia en la fabricación de componentes de dirección y suspensión para equipo original (OE)': 'OE용 조향·현가 부품 제조 경험',
           'Calidad y durabilidad comprobadas de los productos': '검증된 품질·내구성',
           'Amplia cobertura para los vehículos que circulan en Paraguay': '파라과이 운행 차종 커버리지',
           'Experiencia especializada en componentes de dirección y suspensión': '조향·현가 전문성',
           'Más de 70 años de experiencia en fabricación': '70년 이상 제조 경험',
           'Precio competitivo respaldado por experiencia en fabricación OE': 'OE 경험 기반 경쟁력 있는 가격'}
E_NONE_BRAND = {'No consideré ninguna otra marca', 'NINGUNA', 'Ninguna', 'ninguna', 'Ninguno', 'No'}
E_TXT_RULES = [('재고·가용성', r'stock|disponib|existenc|falta de (art|repuesto)|no haya|no conseg|no hay\b'),
               ('가격', r'precio'),
               ('커버리지·품목 다양성', r'cobertura|variedad|modelos|marcas (de|modelo)|suspen|amortiguador|l[ií]nea china|medidas'),
               ('품번·코드 표기', r'c[oó]digo'),
               ('정보·브랜드 인지', r'informaci|promocion'),
               ('제품 설계·품질', r'guarda ?polvo|flexible|romper')]
E_NONE = [r'nada', r'ningun[oa]( en especial)?', r'no tengo comentario', r'no hay opinion']

# ───────── 직원 (S) ─────────
S_ROLE = {'Vendedor de Mostrador (Counterperson)': '카운터 판매 직원', 'Gerente de Tienda': '매장 관리자',
          'Vendedor externo': '외근 영업', 'Representante de Ventas': '영업 담당'}
S_EXP = {'Menos de 1 año': '1년 미만', 'Entre 1 y 3 años': '1~3년', 'Entre 3 y 5 años': '3~5년',
         'Entre 5 y 10 años': '5~10년', 'Más de 10 años': '10년 초과'}
S_CUST = {'Talleres de reparación': '정비소', 'Clientes particulares (DIY)': '개인 고객 (DIY)',
          'Clientes revendedores': '재판매 고객', 'Flotas / empresas': '법인·플릿'}
S_FACTOR = {'Precio': '가격', 'Disponibilidad': '재고·가용성', 'Recomendación del mecánico': '정비사 추천',
            'Garantía': '보증', 'País de origen': '원산지', 'Reputación de la marca': '브랜드 평판',
            'Calidad equivalente a equipo original (OE)': 'OE 수준 품질',
            'Cobertura de aplicaciones vehiculares': '적용 차종 커버리지',
            'Reputacion de la marca': '브랜드 평판'}   # 서술형에 악센트 없이 쓴 답
S_SENS = {'Muy sensibles': '매우 민감', 'Algo sensibles': '다소 민감', 'Neutrales': '보통',
          'La calidad es más importante': '품질이 더 중요', 'La marca es más importante': '브랜드가 더 중요'}
S_SWITCH = {'Mejor precio': '더 나은 가격', 'Mejor calidad del producto': '더 나은 품질', 'Mejor disponibilidad': '더 나은 재고·공급',
            'Recomendación del mecánico': '정비사 추천', 'Promociones o descuentos': '프로모션·할인',
            'Reputación como proveedor de equipo original (OE)': 'OE 공급사 평판', 'Mejor soporte de garantía': '보증 지원',
            'Mayor cobertura de vehículos': '더 넓은 차종 커버리지'}
S_FREQ = {'Muy frecuentemente': '매우 자주', 'Frecuentemente': '자주', 'Algunas veces': '가끔', 'Rara vez': '드묾', 'Nunca': '없음'}
S_PERDAY = {'Menos de 10': '10명 미만', 'Entre 10 y 30': '10~30명', 'Entre 30 y 50': '30~50명', 'Más de 50': '50명 초과'}
S_CAT = {'REPUESTOS': '부품', 'NEUMÁTICOS': '타이어', 'LUBRICANTES': '윤활유', 'BATERIAS': '배터리', 'INDUSTRIAL': '산업용'}
S_PROB = {'Retrasos en el suministro': '공급 지연', 'Problemas de compatibilidad o instalación (Fitment)': '적합성·장착 문제',
          'Fallas del producto': '제품 불량', 'Reclamos de garantía': '보증 클레임', 'Ruido o vibración': '소음·진동',
          'Información incorrecta en el catálogo': '카탈로그 정보 오류'}
S_WALK = {'El producto que busca no está disponible en inventario': '찾는 제품 재고 없음',
          'No hay un producto disponible para el vehículo o modelo que necesita': '해당 차종용 제품 없음',
          'El precio supera las expectativas del cliente': '가격이 기대보다 높음',
          'Decide posponer la compra': '구매 보류', 'Decide comprar en otra tienda o punto de venta': '다른 매장에서 구매',
          'No se comercializa la marca que el cliente busca': '찾는 브랜드 미취급',
          'Es difícil encontrar suficiente información sobre el producto o su aplicación vehicular': '제품·적용 정보 부족'}
S_BARRIER = {'Disponibilidad de inventario inestable': '불안정한 재고', 'Dudas sobre la calidad percibida': '품질에 대한 우려',
             'Los mecánicos no recomiendan la marca': '정비사가 추천하지 않음', 'Bajo reconocimiento de marca': '낮은 브랜드 인지도',
             'Riesgo de devoluciones o garantías': '반품·보증 리스크', 'Cobertura limitada de aplicaciones': '적용 차종 부족',
             'Falta de información técnica o de producto': '기술·제품 정보 부족'}
S_PROMO = {'Descuentos de precio': '가격 할인', 'Incentivos para el personal de mostrador': '카운터 직원 인센티브',
           'Incentivos para mecánicos': '정비사 인센티브', 'Promociones combinadas (bundles)': '묶음 프로모션',
           'Capacitaciones de producto': '제품 교육', 'Eventos locales (obsequios, muestras, sorteos)': '지역 이벤트 (사은품·샘플·경품)',
           'Campañas en redes sociales': 'SNS 캠페인', 'Exhibiciones en el mostrador': '카운터 진열물'}
S_INFO = {'Catálogos, folletos y materiales POP': '카탈로그·전단·POP',
          'Capacitaciones o seminarios impartidos por fabricantes': '제조사 교육·세미나',
          'Recomendaciones de compañeros de trabajo o mecánicos': '동료·정비사 추천',
          'Visitas de representantes de ventas o reuniones comerciales': '영업 담당자 방문·상담',
          'Redes sociales – Facebook': 'SNS · Facebook', 'Redes sociales – Instagram': 'SNS · Instagram',
          'Redes sociales – YouTube': 'SNS · YouTube', 'Comunidades locales y redes de la industria': '지역 커뮤니티·업계 네트워크',
          'Medios especializados, artículos y blogs del sector': '전문 매체·블로그'}
S_FAM = {'Muy familiarizado': '매우 잘 앎', 'Algo familiarizado': '어느 정도 앎', 'Poco familiarizado': '잘 모름',
         'No conocía la marca': '몰랐음'}
S_SUPPORT = {'Mejores precios': '더 나은 가격', 'Mayor rapidez en el suministro y disponibilidad': '빠른 공급·재고',
             'Mayor cobertura de vehículos': '더 넓은 차종 커버리지', 'Capacitación de producto': '제품 교육',
             'Mayor visibilidad de la marca': '브랜드 노출 확대', 'Programas promocionales dirigidos a mecánicos': '정비사 대상 프로모션',
             'Material POP y material promocional para tienda': '매장 POP·판촉물', 'Información técnica y de producto': '기술·제품 정보',
             'Muestras de producto': '제품 샘플'}
S_ARGS = {'Alta calidad y durabilidad del producto': '높은 품질·내구성',
          'Experiencia como proveedor de equipo original (OE) para fabricantes de automóviles a nivel mundial': '글로벌 완성차 OE 공급 경험',
          'Alta calidad a un precio competitivo': '경쟁력 있는 가격의 고품질',
          'Fabricación y control de calidad con base en Corea': '한국 기반 제조·품질관리',
          'Amplia cobertura de vehículos y aplicaciones': '넓은 차종 커버리지',
          'Garantía y servicio posventa confiables': '믿을 수 있는 보증·A/S',
          'Ajuste preciso y compatibilidad con el vehículo': '정확한 적합성',
          'Disponibilidad de guías de instalación y material técnico': '장착 가이드·기술 자료'}
S_TXT_RULES = [('재고·공급 속도', r'stock|stok|disponib|inve?ntario|suministro|reposici|quiebre|existenc|rapidez|abastec'),
               ('가격', r'precio'),
               ('마케팅·브랜드 인지', r'marketing|publicidad|visibilidad|conozca|promoci'),
               ('품목 수·커버리지', r'iten|item|variedad|cobertura|cantidad|l[ií]nea'),
               ('교육·기술 지원', r'capacita|t[eé]cnic|entrenamiento')]
S_NONE = [r'ninguno', r'ninguna', r'nada', r'no']
BRAND_FIX = {'TENACYTY': 'TENACITY'}


def brand_tokens(v):
    out = []
    for t in str(v).split(','):
        t = t.strip().upper()
        if not t: continue
        out.append(BRAND_FIX.get(t, t))
    return out


def build_end(path):
    cols, data = read(path)
    n = len(data)
    g = lambda k: [cell(r, cols.get(k)) for r in data]
    who, _ = dist([[x] for x in g('A1')], E_WHO)
    intent, _ = dist([[x] for x in g('A2')], E_INTENT)
    reasons, _ = dist([split_multi(x, E_REASON) for x in g('A4')], E_REASON)
    ob = []
    for x in g('A5'):
        if not x: ob.append([]); continue
        ob.append(['고려한 브랜드 없음'] if x in E_NONE_BRAND else [b for b in brand_tokens(x)])
    other_brand, _ = dist(ob, None)
    influence, _ = dist([split_multi(x, E_INFL) for x in g('B1')], E_INFL)
    factors, _ = dist([split_multi(x, E_FACTOR) for x in g('B2')], E_FACTOR)
    tier, _ = dist([[x] for x in g('B3')], E_TIER)
    familiar, _ = dist([[x] for x in g('C1')], E_FAM)
    heard, _ = dist([[x] for x in g('C2')], E_HEARD)
    price_vs, _ = dist([[x] for x in g('C3')], E_PRICE)
    repurchase, _ = dist([[x] for x in g('C4')], E_REP)
    sc = [float(x) for x in g('C5') if re.fullmatch(r'\d+(\.\d+)?', x or '')]
    nps = {'n': len(sc), 'avg': round(sum(sc) / len(sc), 2) if sc else None,
           'top': round(sum(1 for s in sc if s >= 5) / len(sc) * 100) if sc else 0,
           'dist': [{'l': f'{k}점', 'c': sum(1 for s in sc if s == k), 'p': round(sum(1 for s in sc if s == k) / len(sc) * 100)} for k in (5, 4, 3, 2, 1)]}
    again, _ = dist([split_multi(x, E_AGAIN) for x in g('D1')], E_AGAIN)
    trust, _ = dist([[x] for x in g('D2')], E_TRUST)
    imp_t = themes(g('E1'), E_TXT_RULES, E_NONE); dif_t = themes(g('E2'), E_TXT_RULES, E_NONE)
    improve, n_imp = dist(imp_t, None); difficulty, n_dif = dist(dif_t, None)
    # 교차: 방문 전 구매 의향 × 가격 인식 (비교 안 함 제외)
    pv = [E_PRICE.get(x, x) for x in g('C3')]
    cmp_n = sum(1 for p in pv if p != '비교 안 함')
    higher = sum(1 for p in pv if p in ('훨씬 비쌈', '조금 비쌈'))
    return {'n': n, 'first': data[0][0].date().isoformat(), 'last': data[-1][0].date().isoformat(),
            'months': months(data), 'who': who, 'intent': intent, 'reasons': reasons, 'other_brand': other_brand,
            'influence': influence, 'factors': factors, 'tier': tier, 'familiar': familiar, 'heard': heard,
            'price_vs': price_vs, 'price_cmp': [round(higher / cmp_n * 100) if cmp_n else 0, higher, cmp_n],
            'repurchase': repurchase, 'nps': nps, 'again': again, 'trust': trust,
            'improve': improve, 'n_improve': n_imp, 'difficulty': difficulty, 'n_difficulty': n_dif}


def build_staff(path):
    cols, data = read(path)
    n = len(data)
    g = lambda k: [cell(r, cols.get(k)) for r in data]
    consent_no = sum(1 for x in g('consent') if x.lower().startswith('no'))
    role, _ = dist([[x] for x in g('A1')], S_ROLE)
    exp, _ = dist([[x] for x in g('A2')], S_EXP)
    ct = []
    for x in g('B1'):
        ct.append([S_CUST[x]] if x in S_CUST else (['정비소·개인 등 혼합 (직접 기재)'] if x else []))
    cust, _ = dist(ct, None)
    brands, _ = dist([brand_tokens(x) for x in g('B2')], None)
    factors, _ = dist([split_multi(x, S_FACTOR) for x in g('B3')], S_FACTOR)
    sens, _ = dist([[x] for x in g('B4')], S_SENS)
    switch, _ = dist([split_multi(x, S_SWITCH) for x in g('B5')], S_SWITCH)
    freq, _ = dist([[x] for x in g('B6')], S_FREQ)
    perday, _ = dist([[x] for x in g('C1')], S_PERDAY)
    cat, _ = dist([split_multi(x, S_CAT) for x in g('C2')], S_CAT)
    prob, _ = dist([split_multi(x, S_PROB) for x in g('C3')], S_PROB)
    walk, _ = dist([split_multi(x, S_WALK) for x in g('C4')], S_WALK)
    barrier, _ = dist([split_multi(x, S_BARRIER) for x in g('C5')], S_BARRIER)
    promo, _ = dist([split_multi(x, S_PROMO) for x in g('C6')], S_PROMO)
    info, _ = dist([split_multi(x, S_INFO) for x in g('C7')], S_INFO)
    fam, _ = dist([[x] for x in g('D1')], S_FAM)
    support, _ = dist([split_multi(x, S_SUPPORT) for x in g('D2')], S_SUPPORT)
    args, _ = dist([split_multi(x, S_ARGS) for x in g('D3')], S_ARGS)
    com_t = themes(g('D4'), S_TXT_RULES, S_NONE)
    comments, n_com = dist(com_t, None)
    # 묶음: SNS 3개 합산 응답자 비율, 정비사 관련(추천 요인·전환 이유·장벽)
    sns = sum(1 for x in g('C7') if 'Redes sociales' in x)
    mech_factor = sum(1 for x in g('B3') if 'Recomendación del mecánico' in x)
    mech_switch = sum(1 for x in g('B5') if 'Recomendación del mecánico' in x)
    mech_barrier = sum(1 for x in g('C5') if 'Los mecánicos no recomiendan' in x)
    mech_any = sum(1 for r in data if any('mecánico' in cell(r, cols.get(k)).lower() or 'mecánicos' in cell(r, cols.get(k)).lower() for k in ('B3', 'B5', 'C5', 'C6', 'D2')))
    stock_any = sum(1 for r in data if any(w in (cell(r, cols.get('C4')) + ' ' + cell(r, cols.get('C5')) + ' ' + cell(r, cols.get('D2'))).lower()
                                            for w in ('no está disponible en inventario', 'inventario inestable', 'rapidez en el suministro')))
    return {'n': n, 'consent_no': consent_no, 'first': data[0][0].date().isoformat(), 'last': data[-1][0].date().isoformat(),
            'months': months(data), 'role': role, 'exp': exp, 'cust': cust, 'brands': brands, 'factors': factors,
            'sens': sens, 'switch': switch, 'freq': freq, 'perday': perday, 'cat': cat, 'prob': prob, 'walk': walk,
            'barrier': barrier, 'promo': promo, 'info': info, 'fam': fam, 'support': support, 'args': args,
            'comments': comments, 'n_comments': n_com,
            'sns_any': [round(sns / n * 100), sns, n], 'mech_any': [round(mech_any / n * 100), mech_any, n],
            'mech': {'factor': mech_factor, 'switch': mech_switch, 'barrier': mech_barrier},
            'stock_any': [round(stock_any / n * 100), stock_any, n]}


def strip_hash(name):
    return re.sub(r'^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}[-_]?|^[0-9a-f]{8,}-', '', os.path.basename(name))


if '--end' in sys.argv or '--staff' in sys.argv:
    if not ('--end' in sys.argv and '--staff' in sys.argv):
        print('--end 와 --staff 둘 다 필요함.'); sys.exit(1)
    pe = sys.argv[sys.argv.index('--end') + 1]
    ps = sys.argv[sys.argv.index('--staff') + 1]
    end = build_end(pe); staff = build_staff(ps)
    agg = dict(_readme='PLUSCAR O2O 설문(파라과이) 집계. 재생성: python3 scripts/sync_pluscar_survey.py --end <E…xlsx> --staff <S…xlsx>',
               src={'end': strip_hash(pe), 'staff': strip_hash(ps)},
               cut=max(end['last'], staff['last']), country='파라과이', partner='PLUSCAR',
               flow='홍보영상 광고 → Instagram 품목검색 → End-User WhatsApp 연결 → 설문',
               end=end, staff=staff,
               note='비율은 각 문항 응답자 기준 · 복수선택 문항은 합계 100% 초과 · 서술형 답은 키워드로 주제 태깅(한 답에 여러 주제 가능). '
                    '직원 설문의 개인정보 동의 「아니오」 응답도 집계에 포함.')
    json.dump(agg, open(OUT, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
else:
    agg = json.load(open(OUT, encoding='utf-8'))

html = open(HTML, encoding='utf-8', newline='').read()
blk = '<script>const PLSV = ' + json.dumps(
    {k: v for k, v in agg.items() if not k.startswith('_')},
    ensure_ascii=False, separators=(',', ':')) + ';</script>'
pat = re.compile(r'<script>const PLSV = \{.*?\};</script>', re.S)
if pat.search(html):
    out = pat.sub(lambda _: blk, html, count=1)
else:
    anchor = '<script>const PLSO = '
    if anchor not in html:
        print('PLSV 자리를 만들 기준(const PLSO)을 찾지 못했음.'); sys.exit(1)
    out = html.replace(anchor, blk + '\n' + anchor, 1)

changed = out != html
if '--check' in sys.argv:
    print('변경 있음' if changed else '변경 없음'); sys.exit(0)
if changed: open(HTML, 'w', encoding='utf-8', newline='').write(out)

e, s = agg['end'], agg['staff']
print(f"PLUSCAR O2O 설문 · End-User {e['n']}건 ({e['first']}~{e['last']}) · 직원 {s['n']}건 ({s['first']}~{s['last']})")
print('  End-User 월별 ' + ' · '.join(f"{m['m']} {m['v']}" for m in e['months']))
print('  직원 월별    ' + ' · '.join(f"{m['m']} {m['v']}" for m in s['months']))
print('promo_dashboard_v10_6.html ' + ('갱신됨' if changed else '변경 없음'))
