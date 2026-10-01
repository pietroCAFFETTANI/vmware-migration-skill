"""Independent check of a quotation workbook built by build_quote.py.

Usage: python verify_quote.py --workbook X.xlsx --rvtools FILE[::SITE] [...] --prices-dir DIR

Re-reads the RVTools files and the price snapshot (does not trust the build script), checks every VM, disk line,
flavor choice, price and formula, then prints the totals Excel will show. Exit code 1 if anything is wrong.
"""
import argparse, re, sys, collections as C
from openpyxl import load_workbook
from rvtools_common import load_inventory, parse_flavors, load_prices, cheapest_fit

ap = argparse.ArgumentParser()
ap.add_argument('--workbook', required=True)
ap.add_argument('--rvtools', action='append', required=True)
ap.add_argument('--prices-dir', required=True)
A = ap.parse_args()

wb = load_workbook(A.workbook)
sm, pl = wb['Summary'], wb['Price_List']
err = []
def chk(cond, msg):
    if not cond: err.append(msg)

vms, excluded = load_inventory([(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools])
ecs, evs, meta = load_prices(A.prices_dir)
x1 = parse_flavors(ecs, lambda p: p['resourceSpecCode'].startswith('x1.'))
all_lin = parse_flavors(ecs, lambda p: True)

# Price_List vs snapshot
P = {}
for r in range(6, pl.max_row + 1):
    a = pl.cell(r, 1).value
    if a in all_lin:
        e = all_lin[a]
        P[a] = dict(vcpu=pl.cell(r, 2).value, ram=pl.cell(r, 3).value, hour=pl.cell(r, 4).value, monthly=pl.cell(r, 6).value,
                    ri=pl.cell(r, 7).value)
        chk((P[a]['vcpu'], P[a]['ram'], P[a]['hour'], P[a]['monthly'], P[a]['ri']) ==
            (e['vcpu'], e['ram'], e['hour'], e['monthly'], e.get('1y_month')), f'Price_List {a} differs from the calculator snapshot')
        chk(pl.cell(r, 5).value == f'=IF(D{r}="","",D{r}*730)' and pl.cell(r, 9).value == f'=IF(G{r}="","",G{r}*12)', f'Price_List formula {a}')
        chk(e.get('1y_month') is not None, f'{a} has no 1-year RI price')
chk(sum(1 for k in P if k in x1) == len(x1), 'not all X1 flavors are in Price_List')
EV = {p['resourceSpecCode']: {x['billingMode']: x.get('amount') for x in p['planList']} for p in evs['product']['ebs_volume']}
disk_rows = {pl.cell(r, 1).value: r for r in range(1, pl.max_row + 1) if pl.cell(r, 2).value in ('GPSSD2.storage', 'GPSSD', 'SAS')}
chk(len(disk_rows) == 3, 'Price_List must have the 3 disk types')
for name, r in disk_rows.items():
    code = pl.cell(r, 2).value
    chk((pl.cell(r, 3).value, pl.cell(r, 5).value, pl.cell(r, 6).value) == (EV[code]['ONDEMAND'], EV[code]['MONTHLY'], EV[code]['YEARLY']), f'disk price {name}')
lic = [r for r in range(1, pl.max_row + 1) if str(pl.cell(r, 1).value).startswith('Windows Server 2025 Datacenter')]
chk(len(lic) == 1, 'Windows license row missing')
LIC_BRL, FX = (pl.cell(lic[0], 3).value, pl.cell(lic[0], 4).value) if lic else (None, None)
if LIC_BRL is None: print('NOTE: Windows license price is blank in Price_List (license columns will show 0).')

plk = lambda col, key: f'INDEX(Price_List!${col}:${col},MATCH({key},Price_List!$A:$A,0))'

def check_sheet(name, src):
    ws = wb[name]
    anchors = [r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value]
    chk(len(anchors) == len(src), f'{name}: {len(anchors)} VMs vs {len(src)} in RVTools')
    merged = {(m.min_row, m.min_col): m.max_row for m in ws.merged_cells.ranges}
    by = {ws.cell(r, 3).value: r for r in anchors}
    chk(set(by) == {v['uuid'] for v in src}, f'{name}: VM UUIDs differ from RVTools')
    gb, comp = 0.0, dict(ppu=0.0, mon=0.0, ri=0.0)
    for v in src:
        r = by.get(v['uuid'])
        if r is None: continue
        last = merged.get((r, 1), r)
        chk((ws.cell(r, 2).value, ws.cell(r, 8).value) == (v['vm'], v['vcpu']) and abs(ws.cell(r, 9).value - v['ram']) < 0.01, f'{name} r{r}: name/vCPU/RAM')
        chk(ws.cell(r, 10).value == len(v['disks']) and last - r + 1 == max(1, len(v['disks'])), f'{name} r{r}: disk lines')
        sizes = [ws.cell(x, 13).value for x in range(r, last + 1)]
        chk(abs(sum(sizes) - sum(s for _, s in v['disks'])) < 0.05, f'{name} r{r}: disk sizes')
        gb += sum(sizes)
        fl = ws.cell(r, 14).value
        best = cheapest_fit(x1, v['vcpu'], v['ram'])
        if best:
            chk(fl == best, f'{name} r{r}: {fl} is not the cheapest X1 ({best})')
        else:
            chk(fl == 'No X1 fit' or (fl in P and P[fl]['vcpu'] >= v['vcpu'] and P[fl]['ram'] + 1e-6 >= v['ram']), f'{name} r{r}: mapped flavor {fl} too small / not priced')
            chk(bool(ws.cell(r, 25).value), f'{name} r{r}: missing observation')
        if fl in P:
            comp['ppu'] += P[fl]['hour'] * 730; comp['mon'] += P[fl]['monthly']; comp['ri'] += P[fl]['ri']
        for j, col in zip(range(15, 19), 'EFGI'):
            chk(ws.cell(r, j).value == f'=IFERROR({plk(col, f"$N{r}")},"")', f'{name} r{r}: compute formula')
        xf = ws.cell(r, 24).value or ''
        chk(all(t in xf for t in (f'O{r}+SUM(T{r}:T{last})', f'P{r}+SUM(U{r}:U{last})', f'Q{r}+SUM(V{r}:V{last})', f'R{r}+SUM(W{r}:W{last})')), f'{name} r{r}: total formula')
        for rr in range(r, last + 1):
            chk(ws.cell(rr, 19).value == '=Summary!$B$10', f'{name} r{rr}: disk type link')
            chk([ws.cell(rr, j).value for j in (20, 21, 22, 23)] ==
                [f'=IFERROR($M{rr}*{plk("D", f"$S{rr}")},"")', f'=IFERROR($M{rr}*{plk("E", f"$S{rr}")},"")',
                 f'=IFERROR($M{rr}*{plk("D", f"$S{rr}")},"")', f'=IFERROR($M{rr}*{plk("D", f"$S{rr}")}*12,"")'], f'{name} r{rr}: disk formulas')
            chk(ws.cell(rr, 26).value == ws.cell(r, 1).value, f'{name} r{rr}: helper site')
    unpriced = sum(1 for r in anchors if ws.cell(r, 14).value == 'No X1 fit')
    return gb, comp, unpriced

ON = [v for v in vms if v['state'] == 'ON']; OFF = [v for v in vms if v['state'] == 'OFF']
res = {'ON': check_sheet('VMs_ON', ON), 'OFF': check_sheet('VMs_OFF', OFF)}

# Summary wiring
modes = ['Pay-per-use x 730 (per month)', 'Monthly package (per month)', '1-year RI (per month)', '1-year RI (1-year total)']
dvs = {str(d.sqref): d.formula1 for d in sm.data_validations.dataValidation}
chk(dvs.get('B11') == '"' + ','.join(modes) + '"' and sm['B11'].value in modes, 'B11 billing-mode drop-down')
chk(dvs.get('B12') == '"No,Yes"' and sm['B12'].value in ('No', 'Yes'), 'B12 include-powered-off switch')
chk(sm['B10'].value in disk_rows, 'B10 disk type not in Price_List')
tables = [r for r in range(1, sm.max_row + 1) if sm.cell(r, 1).value == 'Total in scope (B12)']
chk(len(tables) == 6, f'expected 6 tables with a "Total in scope" line, found {len(tables)}')
for r in tables:
    chk(all('IF($B$12="Yes"' in str(sm.cell(r, j).value) for j in range(2, 5)), f'Summary r{r}: in-scope formula')

# Expected numbers
dr = disk_rows[sm['B10'].value]
d_ppu, d_mon = pl.cell(dr, 3).value * 730, pl.cell(dr, 5).value
lic_pack = (LIC_BRL / FX) if (LIC_BRL and FX) else 0.0
def lic(rows):
    cores = sum(v['vcpu'] for v in rows if v['fam'] == 'Windows')
    return cores, -(-cores // 8), -(-cores // 8) * lic_pack
out = {}
for k, rows in (('ON', ON), ('OFF', OFF)):
    gb, comp, unp = res[k]; cores, packs, lm = lic(rows)
    out[k] = {'Pay-per-use x730 /month': (comp['ppu'], gb * d_ppu, lm), 'Monthly package /month': (comp['mon'], gb * d_mon, lm),
              '1-year RI /month': (comp['ri'], gb * d_ppu, lm)}
    print(f'{k}: {len(rows)} VMs, {gb:,.0f} GB disk, Windows {cores} cores -> {packs} packs, unpriced VMs: {unp}')
inc = sm['B12'].value == 'Yes'
print(f'Expected Summary values (disk = {sm["B10"].value}, B12 = {sm["B12"].value}):')
for mode in out['ON']:
    c, d, l = out['ON'][mode]; c2, d2, l2 = out['OFF'][mode]
    scope = c + d + l + ((c2 + d2 + l2) if inc else 0)
    print(f'  {mode:24} on: compute {c:>11,.2f} disk {d:>10,.2f} license {l:>10,.2f} = {c + d + l:>12,.2f} | '
          f'off: {c2 + d2 + l2:>10,.2f} | in scope: {scope:>12,.2f}')
c, d, l = out['ON']['1-year RI /month']; c2, d2, l2 = out['OFF']['1-year RI /month']
print(f'  {"1-year RI 12-month":24} in scope: {12 * (c + d + l + ((c2 + d2 + l2) if inc else 0)):>12,.2f}')
print(f'Excluded from the RVTools data: {dict(excluded)}')
print('RESULT:', 'OK' if not err else f'{len(err)} problem(s)')
for e in err[:40]: print('  -', e)
sys.exit(1 if err else 0)
