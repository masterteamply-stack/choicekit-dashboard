#!/usr/bin/env python3
"""고객사별 연간 매출 — const REV · REVY.

  python3 scripts/sync_customer_revenue.py --base data_base [--check]

왜 생겼나
  const REV 는 생성 스크립트 없이 손으로 박혀 있었다. 어느 AM 파일의 어떤
  구간인지 적혀 있지 않아 새 AM 파일로 재현이 안 됐다(53곳 중 7곳만 일치).
  기준을 못박고 앞으로는 이 스크립트로만 갱신한다.

무엇을 세나
  캠페인에 들어간 고객사의 전 품목 매출을 '연간'으로 센다.
    REV[원장코드] = [전년 실적 12개월, 당해 실적 + 아직 결산 안 된 달의 예상]
  내부거래는 뺀다. 매출(출하·청구)이라 오더(수주)와 더하지 않는다.

  sync_campaign_revenue.py 의 REVW·REVP 는 같은 자료를 '1~끝달' 동기간으로
  좁혀 센 것이다. 둘은 구간이 달라 서로 비교하지 않는다.

매출코드 → 원장코드 맞추는 법은 sync_campaign_revenue.py 와 같은 규칙을 쓴다.
"""
import argparse, collections, csv, json, os, re

HTML = 'promo_dashboard_v10_6.html'
# 한글을 지우면 국내 고객사 이름이 통째로 빈 문자열이 돼 엉뚱한 매출처에 전부 붙는다.
# (세종파츠플러스가 국내 매출처 25곳 합계로 잡혀 있었음) 그래서 한글은 남긴다.
NORM = re.compile(r'[^0-9A-Z\uac00-\ud7a3]+')
norm = lambda s: NORM.sub('', (s or '').upper().replace('“', '"').replace('”', '"'))
ALIAS = {'GTAVIETNAM': ['551-021']}


def put(html, name, obj):
    m = re.search(r'const %s\s*=\s*(\{.*?\});' % name, html, re.S)
    if m:
        return html[:m.start(1)] + json.dumps(obj, ensure_ascii=False, separators=(',', ':')) + html[m.end(1):]
    m = re.search(r'const REV\s*=', html)
    if not m:
        raise SystemExit('const REV 자리를 찾지 못했음 — %s 를 넣을 곳이 없음.' % name)
    return html[:m.start()] + ('const %s=' % name) + json.dumps(obj, ensure_ascii=False, separators=(',', ':')) + ';\n' + html[m.start():]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--base', default='data_base')
    ap.add_argument('--html', default=HTML)
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--confirmed-through',
                    help='매출표에는 예상으로 들어 있지만 확정으로 보기로 한 마지막 달 (예: 2026-11)')
    a = ap.parse_args()

    html = open(a.html, encoding='utf-8', newline='').read()
    D = json.loads(re.search(r'<script>const D = (\{.*?\});</script>', html, re.S).group(1))
    man = json.load(open(os.path.join(a.base, 'manifest.json'), encoding='utf-8'))
    cut = min(man['sales_meta']['last_actual'].values())          # 전 법인이 결산된 마지막 달
    cutm = '%s-%s' % (cut[:4], cut[4:])
    if a.confirmed_through and a.confirmed_through > cutm: cutm = a.confirmed_through
    y = int(cutm[:4])

    buyers = collections.defaultdict(list)
    for b in csv.DictReader(open(os.path.join(a.base, 'am_buyers.csv'), encoding='utf-8')):
        buyers[norm(b['buyer_name'])].append(b['buyer_code'])

    def cp(x, z):
        i = 0
        while i < min(len(x), len(z)) and x[i] == z[i]: i += 1
        return i

    def find(n):
        if not n: return None          # 이름이 통째로 날아간 경우는 맞추지 않는다
        if n in ALIAS: return ALIAS[n]
        if n in buyers: return buyers[n]
        best, bn = 0, None
        for k in buyers:
            c = cp(n, k)
            if c < 14 or c < 0.6 * min(len(n), len(k)): continue
            if c > best or (c == best and bn and len(k) > len(bn)): best, bn = c, k
        return buyers[bn] if bn else None

    rules, seen, miss = {}, set(), []
    for r in D.get('cust_delta', []):
        code = str(r.get('code') or '')
        if not code or code in seen: continue
        bc = find(norm(r.get('name')))
        if not bc:
            miss.append(r.get('name')); continue
        seen.add(code)
        for b in bc: rules.setdefault(b, code)

    pre, cur, fc = collections.Counter(), collections.Counter(), collections.Counter()
    for r in csv.DictReader(open(os.path.join(a.base, 'am_sales_cat.csv'), encoding='utf-8')):
        if r['is_internal'] == '1': continue
        code = rules.get(r['buyer_code'])
        if not code: continue
        u = float(r['usd'] or 0)
        if not u: continue
        ym = r['month']
        if ym[:4] == str(y - 1):
            pre[code] += u
        elif ym[:4] == str(y):
            cur[code] += u
            if r['is_forecast'] == '1' and ym > cutm: fc[code] += u

    REV = {k: [round(pre.get(k, 0.0), 2), round(cur.get(k, 0.0), 2)]
           for k in sorted(set(pre) | set(cur)) if pre.get(k) or cur.get(k)}
    REVY = {'prev': y - 1, 'cur': y, 'actual_through': cutm,
            'forecast': round(sum(fc.values()), 2),
            'note': '연간 전 품목 매출 · %d 는 실적 · %d 는 %s 까지 실적 + 이후 예상 · 내부거래 제외'
                    % (y - 1, y, cutm)}
    out = put(put(html, 'REV', REV), 'REVY', REVY)
    changed = out != html
    if a.check:
        print('변경 있음' if changed else '변경 없음'); return
    if changed:
        open(a.html, 'w', encoding='utf-8', newline='').write(out)
    tp, tc = sum(v[0] for v in REV.values()), sum(v[1] for v in REV.values())
    print('고객사 %d곳 · %d 실적 $%s → %d 실적+예상 $%s (%+.1f%%)'
          % (len(REV), y - 1, format(round(tp), ','), y, format(round(tc), ','),
             (tc / tp - 1) * 100 if tp else 0))
    print('  그중 예상분 $%s · 실적 마감 %s' % (format(round(sum(fc.values())), ','), cutm))
    if miss: print('  매출표에서 못 찾은 고객사: ' + ' · '.join(miss))
    print('%s %s' % (a.html, '갱신됨' if changed else '변경 없음'))


if __name__ == '__main__':
    main()
