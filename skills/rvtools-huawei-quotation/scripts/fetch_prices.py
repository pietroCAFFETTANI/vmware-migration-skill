"""Download Huawei Cloud list prices (ECS + EVS) and the USD->BRL rate used by the public price calculator.

Usage: python fetch_prices.py <out_dir> [--region sa-brazil-1] [--currency BRL]

These are the same JSON feeds the page https://www.huaweicloud.com/intl/en-us/pricing/calculator.html loads
in the browser (#/ecs and #/evs). Amounts are USD list prices.
"""
import argparse, datetime, json, os, sys, urllib.request

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from rvtools_common import REGIONS

BASE = 'https://portal-intl.huaweicloud.com'
HDR = {'User-Agent': 'Mozilla/5.0', 'Referer': 'https://www.huaweicloud.com/intl/en-us/pricing/calculator.html'}


def get(url):
    with urllib.request.urlopen(urllib.request.Request(url, headers=HDR), timeout=120) as r:
        return json.loads(r.read().decode('utf-8'))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('out_dir')
    ap.add_argument('--region', default='sa-brazil-1', help='calculator region id: ' + ', '.join(f'{k} = {v}' for k, v in REGIONS.items()))
    ap.add_argument('--currency', default='BRL', help='currency for the exchange rate (base is USD)')
    a = ap.parse_args()
    os.makedirs(a.out_dir, exist_ok=True)
    for svc in ('ecs', 'evs'):
        d = get(f'{BASE}/api/calculator/rest/cbc/portalcalculatornodeservice/v4/api/productInfo'
                f'?urlPath={svc}&tag=general.online.portal&region={a.region}&tab=calc&sign=common&language=en-us')
        if d.get('region') != a.region:
            raise SystemExit(f'{svc}: calculator returned region {d.get("region")!r}, expected {a.region!r}')
        json.dump(d, open(os.path.join(a.out_dir, f'{svc}_prices.json'), 'w'))
        print(f'{svc}: {sum(len(v) for v in d["product"].values())} price records')
    fx = get(f'{BASE}/api/cbc/global/rest/cbc/csbpaymentservice/v1/exchange-rate?page_no=1&page_size=5&currency={a.currency}')
    cur = next((x for x in fx.get('data') or [] if not x.get('expireTime')), (fx.get('data') or [None])[0])
    meta = {'region': a.region, 'region_name': REGIONS.get(a.region, a.region), 'retrieved': datetime.date.today().isoformat(),
            'fx_currency': a.currency, 'fx_rate': cur and cur['rate'], 'fx_effective': cur and cur['effectiveTime'][:10]}
    json.dump(meta, open(os.path.join(a.out_dir, 'meta.json'), 'w'), indent=1)
    print(json.dumps(meta))


if __name__ == '__main__':
    main()
