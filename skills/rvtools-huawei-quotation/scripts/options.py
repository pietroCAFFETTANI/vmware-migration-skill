"""What the region sells, measured against this inventory: the answers offered in the base-family questions.

Usage: python options.py --prices-dir DIR --rvtools FILE[::SITE] [...] [--modes payg,ri1] [--json out.json]

For every instance type (General Computing-plus, General Computing, ...) and family (X1, S7n, C7n, ...) of the
region it prints: flavor count, largest flavor, vCPU:RAM ratios, which billing modes have a price, how many VMs
fit, how many would be 2x or more oversized, and the compute cost of the powered-on VMs that fit (first mode).
Then the disk types sold in the region with their price per GB-month.
"""
import argparse, json, collections as C
from rvtools_common import (load_inventory, load_prices, parse_catalog, cheapest_fit, monthly_price, oversize,
                            disk_prices, disk_month_price, MODES, MODE_ORDER, ALT_TYPES, DISK_TYPES, DEFAULT_DISK)

ap = argparse.ArgumentParser()
ap.add_argument('--prices-dir', required=True)
ap.add_argument('--rvtools', action='append', required=True)
ap.add_argument('--modes', default='payg,monthly,ri1', help='billing modes, comma separated: ' + ','.join(MODE_ORDER))
ap.add_argument('--json')
A = ap.parse_args()
modes = [m.strip() for m in A.modes.split(',') if m.strip()]
bad = [m for m in modes if m not in MODES]
if bad: raise SystemExit(f'unknown billing mode(s) {bad}; use {MODE_ORDER}')

vms, _ = load_inventory([(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools])
ecs, evs, meta = load_prices(A.prices_dir)
cat = parse_catalog(ecs)
specs = C.Counter((v['vcpu'], v['ram']) for v in vms)
specs_on = C.Counter((v['vcpu'], v['ram']) for v in vms if v['state'] == 'ON')

fams = C.defaultdict(dict)
for k, e in cat.items():
    fams[(e['type'], e['series'])][k] = e

rows = []
for (ptype, series), fl in fams.items():
    priced = {m: sum(1 for e in fl.values() if monthly_price(e, m)) for m in MODE_ORDER}
    fit = att = 0; cost = 0.0
    for (vc, ram), n in specs.items():
        k = cheapest_fit(fl, vc, ram, modes)
        if k:
            fit += n
            if oversize(fl[k], vc, ram) >= 2: att += n
            cost += monthly_price(fl[k], modes[0]) * specs_on.get((vc, ram), 0)
    rows.append(dict(type=ptype, family=series, flavors=len(fl), max_vcpu=max(e['vcpu'] for e in fl.values()),
                     max_ram=max(e['ram'] for e in fl.values()),
                     ratios=sorted({round(e['ram'] / e['vcpu'], 1) for e in fl.values()}),
                     priced_modes=[m for m in MODE_ORDER if priced[m]], missing_selected=[m for m in modes if not priced[m]],
                     vms_fit=fit, vms_total=len(vms), vms_2x=att, on_compute_cost=round(cost, 2), alt_candidate=ptype in ALT_TYPES))

region_name = meta.get('region_name', meta['region'])
print(f'Region {meta["region"]} ({region_name}), prices retrieved {meta["retrieved"]}; '
      f'{len(vms)} VMs ({sum(1 for v in vms if v["state"] == "ON")} on); modes {modes}; cost column = {MODES[modes[0]]["label"]} USD/month '
      'for the powered-on VMs that fit (not comparable between families that fit different VMs).')
for ptype in sorted({r['type'] for r in rows}, key=lambda t: (t not in ALT_TYPES, t)):
    print(f'\n== {ptype}' + ('' if ptype in ALT_TYPES else '   (not used for alternatives)'))
    print(f'   {"family":8} {"flavors":>7} {"max size":>16} {"GiB/vCPU":18} {"VMs fit":>11} {"2x+ over":>8} {"cost/month":>12}  modes')
    for r in sorted((r for r in rows if r['type'] == ptype), key=lambda r: (-r['vms_fit'], r['on_compute_cost'])):
        miss = f'  MISSING {",".join(r["missing_selected"])}' if r['missing_selected'] else ''
        ratios = ','.join(f'{x:g}' for x in r['ratios'][:6]) + ('…' if len(r['ratios']) > 6 else '')
        print(f'   {r["family"]:8} {r["flavors"]:>7} {r["max_vcpu"]:>5} vCPU/{r["max_ram"]:>5g}G {ratios:18} '
              f'{r["vms_fit"]:>5}/{r["vms_total"]:<5} {r["vms_2x"]:>8} {r["on_compute_cost"]:>12,.0f}  {",".join(r["priced_modes"])}{miss}')

dp = disk_prices(evs)
print('\n== Disk types sold in the region (USD per GB-month; RI modes use pay-per-use disks)')
for name in DISK_TYPES:
    if name in dp:
        d = dp[name]
        mon = disk_month_price(d, 'monthly'); yr = disk_month_price(d, 'yearly')
        print(f'   {name:24} {d["code"]:15} pay-per-use {disk_month_price(d, "payg"):.4f}  monthly {mon or 0:.4f}  yearly/12 {yr or 0:.4f}'
              + ('   (default)' if name == DEFAULT_DISK else ''))
missing = [n for n in DISK_TYPES if n not in dp]
if missing: print(f'   not sold here: {", ".join(missing)}')
if A.json:
    json.dump(dict(region=meta['region'], region_name=region_name, modes=modes, families=rows, disks=dp), open(A.json, 'w'), indent=1)
