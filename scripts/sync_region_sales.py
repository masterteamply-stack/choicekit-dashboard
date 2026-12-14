#!/usr/bin/env python3
"""권역별 전 품목 매출(오더 마스터 B 기준: KV 중복 제외 · 법인 셀인오더·내부거래 제외 · 정가 USD)을 region_sales.json 으로.
  python3 scripts/sync_region_sales.py --csv-dir /tmp/om --cut 11-26
당해(2026)와 전년(2025)을 같은 날짜 구간(1/1 ~ --cut)으로 자름. 권역은 대시보드 권역(CIS·LATAM·MENA·ASIA·NA·EU·KR·OCEANIA)으로
국가(명) 기준 매핑: 우크라이나·조지아 → EU, 대한민국 → KR, 중동+아프리카 → MENA, 러시아 제외."""
import argparse, csv, json, collections, pathlib
ap=argparse.ArgumentParser(); ap.add_argument('--csv-dir',required=True); ap.add_argument('--cut',default='11-26'); ap.add_argument('--year',type=int,default=2026); ap.add_argument('--out',default='region_sales.json')
a=ap.parse_args()
ZONE={'CIS':'CIS','남아메리카':'LATAM','South America':'LATAM','중동':'MENA','Middle East':'MENA','아프리카':'MENA','Africa':'MENA','SWA':'MENA',
      '아시아':'ASIA','Asia':'ASIA','SEA':'ASIA','북아메리카':'NA','North America':'NA','유럽':'EU','Europe':'EU','오세아니아':'OCEANIA','Oceania':'OCEANIA','UZBEK':'CIS','러시아':'RUS','Russia':'RUS'}
CTY={'우크라이나':'EU','Ukraine':'EU','조지아':'EU','Georgia':'EU','대한민국':'KR','Korea':'KR','South Korea':'KR','한국':'KR','러시아':'RUS','Russia':'RUS'}
def ok(r):
    t=r['거래 유형']; return r['KV 중복']=='중복없음' and not('내부거래' in t or t.strip()=='법인 셀인오더')
def region(r):
    c=r['국가(명)'].strip(); z=r['판매 구역(명)'].strip()
    if c in CTY: return CTY[c]
    return ZONE.get(z)
out={'cut':f'{a.year}-{a.cut}','y':a.year,'basis':'B · KV 중복 제외 · 법인 셀인·내부거래 제외 · 정가 USD · 1/1~'+a.cut+' 두 해 같은 구간','regions':{},'unmapped':{}}
for y in (a.year-1,a.year):
    k='a26' if y==a.year else 'a25'
    for r in csv.DictReader(open(pathlib.Path(a.csv_dir)/f'master_{y}.csv',encoding='utf-8')):
        if not ok(r) or r['생성일'][5:10]>a.cut: continue
        v=float(r['정가(USD)'] or 0); rg=region(r)
        if not rg: out['unmapped'][f"{y}|{r['판매 구역(명)']}|{r['국가(명)']}"]=round(out['unmapped'].get(f"{y}|{r['판매 구역(명)']}|{r['국가(명)']}",0)+v,2); continue
        if rg=='RUS': continue
        o=out['regions'].setdefault(rg,{'a25':0.0,'a26':0.0,'n26':set(),'cty26':set()})
        o[k]+=v
        if y==a.year: o['n26'].add(r['판매처']); o['cty26'].add(r['국가(명)'])
for rg,o in out['regions'].items():
    o['a25']=round(o['a25'],2); o['a26']=round(o['a26'],2); o['n26']=len(o['n26']); o['cty26']=len(o['cty26'])
json.dump(out,open(a.out,'w',encoding='utf-8'),ensure_ascii=False,separators=(',',':'))
for rg,o in sorted(out['regions'].items(),key=lambda x:-x[1]['a26']): print(rg,round(o['a25']/1e6,2),round(o['a26']/1e6,2),o['n26'],o['cty26'])
print('unmapped',out['unmapped'])
