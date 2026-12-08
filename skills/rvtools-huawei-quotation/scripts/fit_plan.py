"""Action plan for the VMs the base family can't hold well. Replaces the old No_X1_Fit_Specs.xlsx file.

Usage: python fit_plan.py --prices-dir DIR --rvtools FILE[::SITE] [...] --family X1 --modes payg,ri1 [--json out.json]

Two groups of VM specs (vCPU/RAM) need a decision:
  * ABOVE  - no flavor of the base family fits (VM bigger than its largest flavor, or a vCPU:RAM ratio it lacks).
             Split into "balanced" (<= 4 GiB per vCPU) and "memory-heavy" (> 4 GiB per vCPU).
  * OVERSIZED - the base family fits, but only with a flavor 2x or more the VM in vCPU or RAM (fixed-ratio families).
Plans proposed (identical plans are merged):
  A. Cheapest flavor per spec, any general-purpose x86 family (lowest cost, mixed families).
  B. Fewest families per group: the smallest set of families that holds every spec of the group (usually one per
     group), each spec at the cheapest flavor of those families. Fewer families to operate; may cost a little more.
  C. Like B, but OVERSIZED specs stay in the base family (only when there are OVERSIZED specs).
  X. Custom (--group-family balanced=C7n --group-family memory=M7n ...): a family chosen by the user per group.
Each plan prints the --map arguments; with --json the plans are saved and build_quote.py takes --plan-json FILE --plan-key A.
"""
import argparse, json, collections as C
from rvtools_common import (load_inventory, load_prices, parse_catalog, family, cheapest_fit, monthly_price, oversize,
                            spec_key, MODES, ALT_TYPES)

ap = argparse.ArgumentParser()
ap.add_argument('--prices-dir', required=True)
ap.add_argument('--rvtools', action='append', required=True)
ap.add_argument('--family', required=True, help='base family, e.g. X1, S7n, C7n')
ap.add_argument('--modes', required=True, help='selected billing modes, comma separated (first one ranks the flavors)')
ap.add_argument('--group-family', action='append', default=[],
                help='custom plan X: GROUP=FAMILY, GROUP one of balanced, memory, oversized; FAMILY a series (C7n) or "base". '
                     'Groups not named follow plan A.')
ap.add_argument('--json')
A = ap.parse_args()
modes = [m.strip() for m in A.modes.split(',') if m.strip()]
M0 = modes[0]

vms, _ = load_inventory([(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools])
ecs, evs, meta = load_prices(A.prices_dir)
cat = parse_catalog(ecs)
base = family(cat, A.family)
if not base: raise SystemExit(f'family {A.family!r} is not sold in {meta["region"]}')
BASE = next(iter(base.values()))['series']
alts = {k: e for k, e in cat.items() if e['type'] in ALT_TYPES and all(monthly_price(e, m) for m in modes)}
alt_fams = sorted({e['series'] for e in alts.values()})

by_spec = C.defaultdict(list)
for v in vms: by_spec[(v['vcpu'], v['ram'])].append(v)
price = lambda k: monthly_price(cat[k], M0)
n_on = lambda s: sum(1 for v in by_spec[s] if v['state'] == 'ON')

groups = C.OrderedDict([('ABOVE - balanced', []), ('ABOVE - memory-heavy', []), ('OVERSIZED in base family', [])])
base_pick = {}
for s in sorted(by_spec):
    k = cheapest_fit(base, *s, modes)
    base_pick[s] = k
    if k is None:
        groups['ABOVE - memory-heavy' if s[0] and s[1] / s[0] > 4 else 'ABOVE - balanced'].append(s)
    elif oversize(base[k], *s) >= 2:
        groups['OVERSIZED in base family'].append(s)
groups = C.OrderedDict((g, ss) for g, ss in groups.items() if ss)

region = f'{meta["region"]} ({meta.get("region_name", meta["region"])})'
print(f'Base family {BASE} in {region}; ranking mode: {MODES[M0]["label"]}; alternatives from {", ".join(alt_fams)}.')
if not groups:
    print('All VMs fit the base family without 2x oversizing: no plan needed.')
    if A.json: json.dump(dict(base=BASE, groups={}, plans=[]), open(A.json, 'w'), indent=1)
    raise SystemExit(0)


def describe(k, s):
    e = cat[k]; o = oversize(e, *s)
    return f'{k} ({e["vcpu"]} vCPU/{e["ram"]:g} GiB, {e["series"]})' + (f'  ATTENTION {o:.1f}x' if o >= 2 else '')


def fewest_families(specs):
    """Smallest set of families that holds every spec (greedy: the family fitting the most remaining specs, then the
    cheapest); each spec then takes the cheapest flavor among the chosen families."""
    pools = {fam: family(alts if fam != BASE else {**alts, **base}, fam) for fam in alt_fams + ([BASE] if BASE not in alt_fams else [])}
    left, chosen = set(specs), []
    while left:
        best = None
        for fam, pool in pools.items():
            if fam in chosen: continue
            picks = {s: cheapest_fit(pool, *s, modes) for s in left}
            fit = [s for s, k in picks.items() if k]
            if not fit: continue
            cost = sum(price(picks[s]) * (n_on(s) or len(by_spec[s])) for s in fit)
            key = (-len(fit), cost)
            if best is None or key < best[0]: best = (key, fam, fit)
        if best is None: return None
        chosen.append(best[1]); left -= set(best[2])
    pool = {k: e for fam in chosen for k, e in pools[fam].items()}
    return chosen, {s: cheapest_fit(pool, *s, modes) for s in specs}


plans = C.OrderedDict()
pa = {}
for g, ss in groups.items():
    for s in ss:
        pa[s] = cheapest_fit({**alts, **base}, *s, modes)
plans['A'] = dict(name='Cheapest flavor per spec', picks=pa)
pb, pc, fams_b = {}, {}, {}
for g, ss in groups.items():
    ff = fewest_families(ss)
    if ff is None:
        for s in ss: pb[s] = pa[s]
        fams_b[g] = 'mixed'
    else:
        pb.update(ff[1]); fams_b[g] = ' + '.join(ff[0])
    for s in ss:
        pc[s] = base_pick[s] if g.startswith('OVERSIZED') else pb[s]
plans['B'] = dict(name='Fewest families per group: ' + '; '.join(f'{g} -> {f}' for g, f in fams_b.items()), picks=pb)
if 'OVERSIZED in base family' in groups:
    plans['C'] = dict(name=f'Like B, oversized specs stay in {BASE}', picks=pc)
GKEY = {'balanced': 'ABOVE - balanced', 'memory': 'ABOVE - memory-heavy', 'oversized': 'OVERSIZED in base family'}
if A.group_family:
    px, notes = dict(pa), []
    for item in A.group_family:
        g, _, fam = item.partition('=')
        if g not in GKEY or not fam: raise SystemExit(f'--group-family {item!r}: use balanced|memory|oversized=FAMILY')
        if GKEY[g] not in groups: notes.append(f'{g}: no such group here'); continue
        pool = base if fam.lower() == 'base' else family(cat, fam)
        if not pool: raise SystemExit(f'--group-family {item!r}: family not sold in {meta["region"]}')
        for s in groups[GKEY[g]]:
            k = cheapest_fit(pool, *s, modes)
            if k: px[s] = k
            else: notes.append(f'{spec_key(*s)} does not fit {fam}, kept plan A')
    plans['X'] = dict(name='Custom: ' + ', '.join(A.group_family) + (f' ({"; ".join(notes)})' if notes else ''), picks=px)
seen = {}
for key in list(plans):
    sig = tuple(sorted(plans[key]['picks'].items()))
    if sig in seen:
        plans[seen[sig]]['name'] += f' (same as plan {key})'; del plans[key]
    else:
        seen[sig] = key

for g, ss in groups.items():
    print(f'\n### {g}: {len(ss)} spec(s), {sum(len(by_spec[s]) for s in ss)} VM(s)')
    for s in ss:
        names = [f'{v["vm"]}{" (off)" if v["state"] == "OFF" else ""}' for v in sorted(by_spec[s], key=lambda v: (v['state'], v['vm'] or ''))]
        cur = f'base {describe(base_pick[s], s)}' if base_pick[s] else f'no {BASE} flavor fits'
        print(f'- {s[0]} vCPU / {s[1]:g} GiB  x{len(names)} [{", ".join(names[:8])}{f", +{len(names) - 8} more" if len(names) > 8 else ""}]  ({cur})')
        for key, p in plans.items():
            print(f'    plan {key}: {describe(p["picks"][s], s) if p["picks"][s] else "NO FLAVOR FITS - leave unpriced"}')

out_plans = []
print(f'\n### Plans (cost = {MODES[M0]["label"]}, USD per month, powered-on VMs of these groups only)')
for key, p in plans.items():
    cost = sum(price(k) * n_on(s) for s, k in p['picks'].items() if k)
    maps = [f'{spec_key(*s)}={k}' for s, k in sorted(p['picks'].items()) if k and k != base_pick.get(s)]
    att = sum(len(by_spec[s]) for s, k in p['picks'].items() if k and oversize(cat[k], *s) >= 2)
    nfam = sorted({cat[k]['series'] for k in p['picks'].values() if k})
    print(f'Plan {key} - {p["name"]}: {cost:,.2f}/month; families {", ".join(nfam)}; {att} VM(s) still 2x+ oversized')
    print('   build args: ' + (' '.join(f'--map "{m}"' for m in maps) or '(none)'))
    out_plans.append(dict(key=key, name=p['name'], cost=round(cost, 2), families=nfam, attention_vms=att, maps=maps))
if A.json:
    json.dump(dict(base=BASE, mode=M0, groups={g: [dict(spec=spec_key(*s), vms=[v['vm'] for v in by_spec[s]]) for s in ss] for g, ss in groups.items()},
                   plans=out_plans), open(A.json, 'w'), indent=1)
