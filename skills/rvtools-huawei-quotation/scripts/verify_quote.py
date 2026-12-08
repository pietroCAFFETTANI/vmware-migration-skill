"""Independent check of a quotation workbook built by build_quote.py.

Usage: python verify_quote.py --workbook X.xlsx --rvtools FILE[::SITE] [...] --prices-dir DIR

Reads the answers the workbook was built with (hidden _config sheet: family, billing modes, disk type, accepted
plan) and prints them so they can be compared with what the user chose. Everything else is re-derived from the
RVTools files and the price snapshot (the build script is not trusted): every VM, disk line, flavor choice, price
and formula is checked, then the totals Excel will show are printed. Exit code 1 if anything is wrong.
"""
import argparse, json, sys, collections as C
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter as L
from rvtools_common import (load_inventory, load_prices, parse_catalog, family, cheapest_fit, monthly_price, oversize,
                            disk_prices, disk_month_price, parse_maps, MODES)

ap = argparse.ArgumentParser()
ap.add_argument('--workbook', required=True)
ap.add_argument('--rvtools', action='append', required=True)
ap.add_argument('--prices-dir', required=True)
A = ap.parse_args()

wb = load_workbook(A.workbook)
sm, pl = wb['Summary'], wb['Price_List']
cfg = json.loads(wb['_config']['A1'].value)
col = cfg['columns']; HDR = col['header_row']
SEL, RANK0 = cfg['modes'], cfg['rank_mode']
RANK = [RANK0] + [m for m in SEL if m != RANK0]
err = []
def chk(cond, msg):
    if not cond: err.append(msg)

print(f'Built with: region {cfg["region"]}, family {cfg["family"]}, modes {SEL} (ranked by {RANK0}), disk {cfg["disk_type"]}, '
      f'include off {cfg["include_off"]}, plan "{cfg["plan_label"]}", maps {cfg["maps"] or "none"}')

vms, excluded = load_inventory([(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools])
ecs, evs, meta = load_prices(A.prices_dir)
chk(meta['region'] == cfg['region'], f'price snapshot is {meta["region"]}, workbook says {cfg["region"]}')
cat = parse_catalog(ecs)
base = family(cat, cfg['family'])
MAP = parse_maps([f'{k}={v}' for k, v in cfg['maps'].items()])
DISKS = disk_prices(evs)

# ---- Price_List vs snapshot
FLV_COLS = {'payg': 7, 'monthly': 8, 'yearly': 10, 'ri1': 11, 'ri3': 12}
rows = {}
for r in range(1, pl.max_row + 1):
    a = pl.cell(r, 1).value
    if a in cat and r not in rows.values():
        e = cat[a]; rows[a] = r
        got = (pl.cell(r, 4).value, pl.cell(r, 5).value, pl.cell(r, 6).value, pl.cell(r, 8).value, pl.cell(r, 9).value,
               pl.cell(r, 11).value, pl.cell(r, 12).value)
        chk(got == (e['vcpu'], e['ram'], e.get('payg'), e.get('monthly'), e.get('yearly'), e.get('ri1'), e.get('ri3')),
            f'Price_List {a} differs from the calculator snapshot')
        chk(pl.cell(r, 7).value == f'=IF(F{r}="","",F{r}*730)' and pl.cell(r, 10).value == f'=IF(I{r}="","",I{r}/12)', f'Price_List formula {a}')
chk(set(base) <= set(rows), f'not every {cfg["family"]} flavor is in Price_List')
chk(set(MAP.values()) <= set(rows), 'a mapped flavor is missing from Price_List')
disk_rows = {pl.cell(r, 1).value: r for r in range(1, pl.max_row + 1) if pl.cell(r, 1).value in DISKS and pl.cell(r, 2).value == DISKS[pl.cell(r, 1).value]['code']}
chk(set(disk_rows) == set(DISKS), f'Price_List disk types {sorted(disk_rows)} vs sold in region {sorted(DISKS)}')
for name, r in disk_rows.items():
    d = DISKS[name]
    chk((pl.cell(r, 3).value, pl.cell(r, 5).value, pl.cell(r, 6).value) == (d['payg'], d.get('monthly'), d.get('yearly')), f'disk price {name}')
lic = [r for r in range(1, pl.max_row + 1) if str(pl.cell(r, 1).value).startswith('Windows Server 2025 Datacenter')]
chk(len(lic) == 1, 'Windows license row missing')
LIC_BRL, FX = (pl.cell(lic[0], 3).value, pl.cell(lic[0], 4).value) if lic else (None, None)
if LIC_BRL is None: print('NOTE: Windows license price is blank in Price_List (license columns will show 0).')

# ---- Summary inputs (defined names)
names = {}
for nm in ('DiskType', 'BillingMode', 'IncludeOff'):
    dn = wb.defined_names.get(nm)
    chk(dn is not None, f'defined name {nm} missing')
    if dn:
        sh, ref = list(dn.destinations)[0]
        names[nm] = wb[sh][ref.replace('$', '')].value
dvs = {str(d.sqref): d.formula1 for d in sm.data_validations.dataValidation}
labels = [MODES[m]['label'] for m in SEL]
chk(names.get('BillingMode') in labels, f'BillingMode {names.get("BillingMode")!r} not one of the quoted modes')
chk(names.get('IncludeOff') in ('No', 'Yes'), 'IncludeOff must be No/Yes')
chk(names.get('DiskType') in DISKS, f'DiskType {names.get("DiskType")!r} not sold in the region')
chk('"' + ','.join(labels) + '"' in dvs.values(), 'BillingMode drop-down')

# ---- VM sheets
plk = lambda c, key: f'INDEX(Price_List!${c}:${c},MATCH({key},Price_List!$A:$A,0))'
FL = L(col['flavor'])
DISK_COLS = {'payg': 'D', 'monthly': 'E', 'yearly': 'G'}


def expected_flavor(v):
    s = (v['vcpu'], v['ram'])
    return MAP.get(s) or cheapest_fit(base, *s, RANK) or 'No fit'


def check_sheet(name, src):
    ws = wb[name]
    anchors = [r for r in range(HDR + 1, ws.max_row + 1) if ws.cell(r, 1).value]
    chk(len(anchors) == len(src), f'{name}: {len(anchors)} VMs vs {len(src)} in RVTools')
    merged = {(m.min_row, m.min_col): m.max_row for m in ws.merged_cells.ranges}
    by = {ws.cell(r, 3).value: r for r in anchors}
    chk(set(by) == {v['uuid'] for v in src}, f'{name}: VM UUIDs differ from RVTools')
    gb, comp, unp = 0.0, C.Counter(), 0
    for v in src:
        r = by.get(v['uuid'])
        if r is None: continue
        last = merged.get((r, 1), r)
        chk((ws.cell(r, 2).value, ws.cell(r, 8).value) == (v['vm'], v['vcpu']) and abs(ws.cell(r, 9).value - v['ram']) < 0.01, f'{name} r{r}: name/vCPU/RAM')
        chk(ws.cell(r, 10).value == len(v['disks']) and last - r + 1 == max(1, len(v['disks'])), f'{name} r{r}: disk lines')
        sizes = [ws.cell(x, col['dsize']).value for x in range(r, last + 1)]
        chk(abs(sum(sizes) - sum(s for _, s in v['disks'])) < 0.05, f'{name} r{r}: disk sizes')
        gb += sum(sizes)
        fl, want = ws.cell(r, col['flavor']).value, expected_flavor(v)
        chk(fl == want, f'{name} r{r} {v["vm"]}: flavor {fl}, expected {want}')
        if fl == 'No fit':
            unp += 1; chk(cfg['allow_unpriced'], f'{name} r{r}: unpriced VM but the build did not allow it')
        elif fl in cat:
            if (v['vcpu'], v['ram']) in MAP or oversize(cat[fl], v['vcpu'], v['ram']) >= 2:
                chk(bool(ws.cell(r, col['note']).value), f'{name} r{r}: missing observation')
            for m in SEL: comp[m] += monthly_price(cat[fl], m)
        for m in SEL:
            c_ = {'payg': 'G', 'monthly': 'H', 'yearly': 'J', 'ri1': 'K', 'ri3': 'L'}[m]
            chk(ws.cell(r, col['comp'][m]).value == f'=IFERROR({plk(c_, f"${FL}{r}")},"")', f'{name} r{r}: compute formula {m}')
        xf = ws.cell(r, col['total']).value or ''
        for m in SEL:
            cc, dc = L(col['comp'][m]), L(col['dcost'][m])
            chk(f'{cc}{r}+SUM({dc}{r}:{dc}{last})' in xf, f'{name} r{r}: total formula ({m})')
        for rr in range(r, last + 1):
            chk(ws.cell(rr, col['dtype']).value == '=DiskType', f'{name} r{rr}: disk type link')
            for m in SEL:
                want_f = f'=IFERROR(${L(col["dsize"])}{rr}*{plk(DISK_COLS[MODES[m]["disk"]], f"${L(col["dtype"])}{rr}")},"")'
                chk(ws.cell(rr, col['dcost'][m]).value == want_f, f'{name} r{rr}: disk formula {m}')
            chk(ws.cell(rr, col['helper']).value == ws.cell(r, 1).value, f'{name} r{rr}: helper site')
    return gb, comp, unp


ON = [v for v in vms if v['state'] == 'ON']; OFF = [v for v in vms if v['state'] == 'OFF']
res = {'ON': check_sheet('VMs_ON', ON), 'OFF': check_sheet('VMs_OFF', OFF)}

# ---- expected numbers (Excel shows these on open)
d = DISKS.get(names.get('DiskType')) or DISKS[cfg['disk_type']]
lic_pack = (LIC_BRL / FX) if (LIC_BRL and FX) else 0.0
def lic(rows):
    cores = sum(v['vcpu'] for v in rows if v['fam'] == 'Windows')
    return cores, -(-cores // 8), -(-cores // 8) * lic_pack
inc = names.get('IncludeOff') == 'Yes'
for k, rows_ in (('ON', ON), ('OFF', OFF)):
    gb, _, unp = res[k]; cores, packs, _ = lic(rows_)
    print(f'{k}: {len(rows_)} VMs, {gb:,.0f} GB disk, Windows {cores} cores -> {packs} packs, unpriced VMs: {unp}')
print(f'Expected Summary values, USD per month (disk = {d["code"]}, IncludeOff = {names.get("IncludeOff")}, BillingMode = {names.get("BillingMode")}):')
for m in SEL:
    dm = disk_month_price(d, MODES[m]['disk']) or 0
    vals = {}
    for k, rows_ in (('ON', ON), ('OFF', OFF)):
        gb, comp, _ = res[k]
        vals[k] = (comp[m], gb * dm, lic(rows_)[2])
    c, dd, l = vals['ON']; c2, d2, l2 = vals['OFF']
    scope = c + dd + l + ((c2 + d2 + l2) if inc else 0)
    term = MODES[m]['term']
    print(f'  {MODES[m]["label"]:24} on: compute {c:>11,.2f} disk {dd:>10,.2f} license {l:>10,.2f} = {c + dd + l:>12,.2f} | '
          f'off: {c2 + d2 + l2:>10,.2f} | in scope: {scope:>12,.2f}/month, {scope * 12:>13,.2f}/12 months'
          + (f', {scope * term:>13,.2f} over {term} months' if term > 12 else ''))
print(f'Excluded from the RVTools data: {dict(excluded)}')
print('RESULT:', 'OK' if not err else f'{len(err)} problem(s)')
for e in err[:40]: print('  -', e)
sys.exit(1 if err else 0)
