"""Build the Huawei Cloud IaaS quotation workbook from one or more RVTools exports.

Usage:
  python build_quote.py --rvtools FILE[::SITE] [--rvtools FILE2[::SITE2]] --customer NAME --out-dir DIR --prices-dir DIR
                        [--win-license-brl <BRL per 8-core pack>] [--fx-rate 5.22] [--disk-type "General Purpose SSD V2"]
                        [--include-off No|Yes]

Outputs in --out-dir:
  <Customer>_VMware_Quotation.xlsx   Summary / VMs_ON / VMs_OFF / Price_List
  No_X1_Fit_Specs.xlsx               distinct specs above X1 limits, column E = flavor used (pre-filled with the
                                     cheapest C7n/M7n that fits; edit it and re-run to change the mapping)
  quote_facts.json                   numbers for the ADR
"""
import argparse, os, re, json, collections as C
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as L
from rvtools_common import load_inventory, parse_flavors, load_prices, cheapest_fit

ap = argparse.ArgumentParser()
ap.add_argument('--rvtools', action='append', required=True, help='RVTools xlsx, optionally FILE::SITE_LABEL')
ap.add_argument('--customer', required=True)
ap.add_argument('--out-dir', required=True)
ap.add_argument('--prices-dir', required=True, help='folder written by fetch_prices.py')
ap.add_argument('--win-license-brl', type=float, default=None,
                help='Windows Server Datacenter 8-core pack price in BRL per month (blank = fill in Price_List later)')
ap.add_argument('--win-license-source', default='customer/partner license quote')
ap.add_argument('--fx-rate', type=float, default=None, help='BRL per USD (default: Huawei calculator rate from meta.json)')
ap.add_argument('--disk-type', default='General Purpose SSD V2', choices=['General Purpose SSD V2', 'General Purpose SSD', 'High I/O'])
ap.add_argument('--include-off', default='No', choices=['No', 'Yes'], help='default of the Summary switch')
A = ap.parse_args()

CUSTOMER, OUT_DIR = A.customer, A.out_dir
os.makedirs(OUT_DIR, exist_ok=True)
OUT = os.path.join(OUT_DIR, f'{re.sub(r"[^A-Za-z0-9_-]+", "_", CUSTOMER)}_VMware_Quotation.xlsx')
MAP_FILE = os.path.join(OUT_DIR, 'No_X1_Fit_Specs.xlsx')
WIN_LIC = 'Windows Server 2025 Datacenter - 8 Core License Pack (1-year term)'
MODES = ['Pay-per-use x 730 (per month)', 'Monthly package (per month)', '1-year RI (per month)', '1-year RI (1-year total)']

sources = [(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools]
vms, excluded = load_inventory(sources)
ON = [v for v in vms if v['state'] == 'ON']
OFF = [v for v in vms if v['state'] == 'OFF']
SITES = sorted({v['site'] for v in ON}) or ['Site']

ecs, evs, meta = load_prices(A.prices_dir)
FX = A.fx_rate or meta['fx_rate']
x1 = parse_flavors(ecs, lambda p: p['resourceSpecCode'].startswith('x1.'))
big = parse_flavors(ecs, lambda p: p.get('series') in ('C7n', 'M7n'))   # suggestion pool for VMs above X1 limits
X1_MAX = (max(e['vcpu'] for e in x1.values()), max(e['ram'] for e in x1.values()))
all_lin = parse_flavors(ecs, lambda p: True)
fmt = lambda x: f'{x:g}'

# ---------- manual mapping file for specs above X1 limits ----------
no_fit = C.Counter((v['vcpu'], v['ram'], v['state']) for v in vms if cheapest_fit(x1, v['vcpu'], v['ram']) is None)
specs = sorted({(a, b) for a, b, _ in no_fit})
by_size = {(e['series'].lower(), e['vcpu'], e['ram']): k for k, e in all_lin.items() if e.get('series')}

def parse_mapping(txt):
    txt = str(txt).strip()
    if txt in all_lin:
        return txt
    m = re.match(r'\s*([a-z0-9]+)\s*(\d+)\s*vCPU\s*(\d+(?:\.\d+)?)\s*G', txt, re.I)
    if m and (m.group(1).lower(), int(m.group(2)), float(m.group(3))) in by_size:
        return by_size[(m.group(1).lower(), int(m.group(2)), float(m.group(3)))]
    raise SystemExit(f'No_X1_Fit_Specs.xlsx: cannot find flavor {txt!r} in the price list (use a code like c7n.6xlarge.2)')

manual_map, listed = {}, set()
if os.path.exists(MAP_FILE):
    for row in load_workbook(MAP_FILE).active.iter_rows(min_row=5, values_only=True):
        if isinstance(row[0], (int, float)):
            listed.add((row[0], row[1]))
            if len(row) > 4 and row[4]:          # a blank cell means "leave unpriced" on purpose
                manual_map[(row[0], row[1])] = parse_mapping(row[4])
new_specs = [s for s in specs if s not in listed]
for s in new_specs:                       # suggestion: cheapest C7n / M7n that fits
    sug = cheapest_fit(big, *s)
    if sug: manual_map[s] = sug
flv_extra = {k: all_lin[k] for k in set(manual_map.values())}
for (sv, sr), k in manual_map.items():
    if all_lin[k]['vcpu'] < sv or all_lin[k]['ram'] + 1e-6 < sr:
        print(f'WARNING: No_X1_Fit_Specs.xlsx maps {sv} vCPU / {fmt(sr)} GiB to {k} '
              f'({all_lin[k]["vcpu"]} vCPU / {fmt(all_lin[k]["ram"])} GiB), which is smaller than the VM.')
ALL_FLV = {**x1, **flv_extra}

def pick_flavor(vcpu, ram):
    return cheapest_fit(x1, vcpu, ram) or manual_map.get((vcpu, ram), 'No X1 fit')

def observation(vcpu, ram, spec):
    if spec == 'No X1 fit':
        return (f'VM {fmt(vcpu)} vCPU / {fmt(ram)} GiB exceeds X1 limits (max {X1_MAX[0]} vCPU / {fmt(X1_MAX[1])} GiB) and has no '
                'mapping in No_X1_Fit_Specs.xlsx; not priced.')
    if spec in x1:
        return None
    e = ALL_FLV[spec]
    fam_name = {'c7n': 'C7n general-purpose', 'm7n': 'M7n memory-optimized'}.get(spec.split('.')[0], spec.split('.')[0].upper())
    lines = [f'VM {fmt(vcpu)} vCPU / {fmt(ram)} GiB exceeds X1 limits (max {X1_MAX[0]} vCPU / {fmt(X1_MAX[1])} GiB): '
             f'mapped to {spec} ({e["vcpu"]} vCPU / {fmt(e["ram"])} GiB, {fam_name}, fixed 1:{spec.split(".")[-1]} vCPU:RAM).']
    over = [(n, h, w, h / w) for n, h, w in [('vCPU', e['vcpu'], vcpu), ('RAM', e['ram'], ram)] if w and h > w + 1e-6]
    if not over:
        lines.append('Exact match: no oversizing.')
    ram_over = any(n == 'RAM' for n, *_ in over)
    for n, h, w, k in over:
        unit = '' if n == 'vCPU' else ' GiB'
        if n == 'RAM':
            why = 'the family has a fixed vCPU:RAM ratio, so RAM comes with the vCPU count'
        elif ram_over:
            why = 'no flavor in this family has exactly this size'
        else:
            why = 'the RAM needed only comes with this vCPU count (fixed vCPU:RAM ratio)'
        lines.append(f'{n} oversized: {fmt(w)}{unit} -> {fmt(h)}{unit} (+{fmt(h - w)}{unit}, {k:.1f}x) because {why}.')
    if any(k >= 2 for *_, k in over):
        lines.insert(0, 'ATTENTION - spec far above the VM:')
        lines.append('This pays for capacity the VM does not use; review with the customer '
                     '(e.g. right-size the VM, or pick another family) before final pricing.')
    return ' '.join(lines)

# ---------- styles ----------
ARIAL = 'Arial'
HDR_FILL = PatternFill('solid', fgColor='1F3864'); HDR_FONT = Font(name=ARIAL, bold=True, color='FFFFFF', size=10)
SUB_FILL = PatternFill('solid', fgColor='D9E1F2'); OFF_FILL = PatternFill('solid', fgColor='F2F2F2')
INPUT_FILL = PatternFill('solid', fgColor='FFFF00')
BODY = Font(name=ARIAL, size=10); BOLD = Font(name=ARIAL, size=10, bold=True); BLUE = Font(name=ARIAL, size=10, color='0000FF')
NOTE = Font(name=ARIAL, size=9, italic=True)
thin = Side(style='thin', color='BFBFBF'); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center'); VMID = Alignment(vertical='center')

def header(ws, r, c, labels, widths=None):
    for j, lab in enumerate(labels):
        cell = ws.cell(r, c + j, lab)
        cell.fill, cell.font, cell.border = HDR_FILL, HDR_FONT, BOX
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        if widths: ws.column_dimensions[L(c + j)].width = widths[j]

wb = Workbook()
summary = wb.active; summary.title = 'Summary'

# ---------- VM sheets (VMs_ON / VMs_OFF share one layout) ----------
VM_COLS = ['Site', 'VM', 'VM UUID', 'Environment', 'OS', 'OS Family', 'OS Flag', 'vCPU', 'RAM (GiB)',
           '# Disks', 'Total Disk (GiB)', 'Disk', 'Disk Size (GiB)',
           'Target Flavor', 'Compute Pay-per-use × 730 (USD/month)', 'Compute Monthly package (USD/month)',
           'Compute 1-year RI (USD/month)', 'Compute 1-year RI total (USD)',
           'Disk Type', 'Disk Pay-per-use × 730 (USD/month)', 'Disk Monthly package (USD/month)',
           'Disk with RI: Pay-per-use × 730 (USD/month)', 'Disk with RI: Pay-per-use × 730 × 12 (USD)',
           'Total (USD) — billing mode from Summary', 'Notes', 'Site (all lines)']
VM_W = [14, 30, 38, 14, 44, 14, 10, 7, 10, 8, 14, 10, 12, 16, 15, 15, 14, 14, 20, 15, 15, 15, 15, 18, 120, 8]
MERGED = list(range(1, 12)) + list(range(14, 19)) + [24, 25]
plk = lambda col, key: f'INDEX(Price_List!${col}:${col},MATCH({key},Price_List!$A:$A,0))'
MODES_ARR = ','.join(f'"{m}"' for m in MODES)
COMMENTS = [
    (4, 'Inferred from the VM network (port group) / anti-affinity rule name: DMZ, PRD, HOMOLOG/HLG/STG, DESENV/DEV, DEMO. "Unclassified" = no marker; confirm with the customer.'),
    (5, 'OS according to VMware Tools; falls back to the VM configuration file when Tools data is missing.'),
    (7, 'EOL = end of life (CentOS, Windows Server 2003/2008/2012, RHEL 6/7, Debian 9/10, 32-bit). Licensed = OS with license cost (Windows, RHEL, SUSE). OK = free distro.'),
    (11, 'Sum of the VM disk capacities (vDisk tab). Allocated size, not space used inside the guest.'),
    (14, 'Cheapest X1 flavor (by pay-per-use price) with vCPU and RAM >= the VM. VMs above X1 limits use the mapping in '
         'No_X1_Fit_Specs.xlsx (see Notes). Written as a value: overwrite it to change the target; prices follow.'),
    (19, 'Defaults to Summary!B10 (default disk type). Overwrite per disk if needed; must match a disk type name in Price_List.'),
    (22, 'With RI compute, disks are billed pay-per-use (RI cannot be combined with yearly disks): disk size × pay-per-use price × 730 hours.'),
    (23, '12 months of pay-per-use disk: disk size × pay-per-use price × 730 × 12.'),
    (24, 'Compute + all disks of the VM, in the billing mode chosen in Summary!B11. "per month" modes = USD per month; '
         '"1-year total" = total for 12 months. Blank when No X1 fit. Windows license not included (see Summary).'),
    (26, 'Helper: site repeated on every disk line so Summary can total disk costs.')]

def write_vm_sheet(name, rows):
    ws = wb.create_sheet(name)
    header(ws, 1, 1, VM_COLS, VM_W)
    r = 2
    for v in sorted(rows, key=lambda x: (x['site'], x['fam'], (x['vm'] or '').lower())):
        dl = v['disks'] or [('(no disk)', 0.0)]
        n, last = len(dl), r + len(dl) - 1
        for j, val in enumerate([v['site'], v['vm'], v['uuid'], v['env'], v['os'], v['fam'], v['flag'], v['vcpu'], v['ram'],
                                 len(v['disks']), round(sum(s for _, s in v['disks']), 2)], start=1):
            ws.cell(r, j, val)
        fl = pick_flavor(v['vcpu'], v['ram'])
        ws.cell(r, 14, fl)
        obs = observation(v['vcpu'], v['ram'], fl)
        if obs: ws.cell(r, 25, obs)
        for j, col in zip(range(15, 19), 'EFGI'):
            ws.cell(r, j, f'=IFERROR({plk(col, f"$N{r}")},"")')
        for k, (lab, size) in enumerate(dl):
            rr = r + k
            ws.cell(rr, 12, lab); ws.cell(rr, 13, round(size, 2))
            ws.cell(rr, 19, '=Summary!$B$10')
            ws.cell(rr, 20, f'=IFERROR($M{rr}*{plk("D", f"$S{rr}")},"")')
            ws.cell(rr, 21, f'=IFERROR($M{rr}*{plk("E", f"$S{rr}")},"")')
            ws.cell(rr, 22, f'=IFERROR($M{rr}*{plk("D", f"$S{rr}")},"")')
            ws.cell(rr, 23, f'=IFERROR($M{rr}*{plk("D", f"$S{rr}")}*12,"")')
            ws.cell(rr, 26, v['site'])
        ws.cell(r, 24, f'=IF($N{r}="No X1 fit","",IFERROR(CHOOSE(MATCH(Summary!$B$11,{{{MODES_ARR}}},0),'
                       f'O{r}+SUM(T{r}:T{last}),P{r}+SUM(U{r}:U{last}),Q{r}+SUM(V{r}:V{last}),R{r}+SUM(W{r}:W{last})),""))')
        for rr in range(r, last + 1):
            for j in range(1, len(VM_COLS) + 1):
                c = ws.cell(rr, j); c.font, c.border = BODY, BOX
                c.alignment = CENTER if j in (1, 4, 6, 7, 8, 9, 10, 14) else VMID
                if j in (9, 11, 13) or 15 <= j <= 18 or 20 <= j <= 24: c.number_format = '#,##0.00'
            ws.cell(rr, 14).font = BLUE; ws.cell(rr, 24).font = BOLD
        if n > 1:
            for j in MERGED:
                ws.merge_cells(start_row=r, start_column=j, end_row=last, end_column=j)
        r = last + 1
    ws.freeze_panes = 'C2'
    ws.auto_filter.ref = f'A1:{L(len(VM_COLS))}{max(r - 1, 1)}'
    ws.column_dimensions['C'].hidden = True; ws.column_dimensions['Z'].hidden = True
    ws.row_dimensions[1].height = 45
    for col, txt in COMMENTS:
        ws.cell(1, col).comment = Comment(txt, 'Quotation')
    if name == 'VMs_OFF':
        ws.sheet_properties.tabColor = '808080'
        ws.cell(1, 1).comment = Comment('Powered-off VMs. Counted in the Summary totals only when Summary!B12 = "Yes" '
                                        '(customer decision).', 'Quotation')

write_vm_sheet('VMs_ON', ON)
write_vm_sheet('VMs_OFF', OFF)

# ---------- Summary ----------
ws = summary
ws.column_dimensions['A'].width = 34
for c_ in 'BCDEFGH': ws.column_dimensions[c_].width = 20
ws['A1'] = f'{CUSTOMER} — VMware to Huawei Cloud (IaaS) quotation'; ws['A1'].font = Font(name=ARIAL, size=14, bold=True)
ws['A2'] = 'Like-for-like IaaS sizing. Modernization (PaaS, right-sizing) is out of scope for this phase.'; ws['A2'].font = BODY
ws['A4'] = 'Assumptions'; ws['A4'].font = BOLD
excl_txt = '; '.join(f'{n} {k}' for k, n in excluded.items())
assume = [('Source', ', '.join(os.path.basename(p) for p, _ in sources) + ' (tabs vCPU, vMemory, vDisk)'),
          ('Target region', f'Huawei Cloud {meta["region"]} (LA-São Paulo1)' if meta['region'] == 'sa-brazil-1' else f'Huawei Cloud {meta["region"]}'),
          ('Sizing', 'Current vCPU / RAM per VM; disk = allocated vDisk capacity'),
          ('Scope', f'{len(ON)} powered-on VMs (VMs_ON); {len(OFF)} powered-off VMs in VMs_OFF, counted only if B12 = Yes.'
                    + (f' Excluded: {excl_txt}.' if excl_txt else '')),
          ('Currency', 'USD (Huawei Cloud list prices, see Price_List)'),
          ('Default disk type', A.disk_type),
          ('Billing mode for VM Total', MODES[2]),
          ('Include powered-off VMs in totals', A.include_off)]
for i, (k, v) in enumerate(assume, start=5):
    ws.cell(i, 1, k).font = BOLD; c = ws.cell(i, 2, v); c.font = BODY
assert ws['A10'].value == 'Default disk type' and ws['A11'].value.startswith('Billing') and ws['A12'].value.startswith('Include')
for addr, opts, note in [('B10', None, 'Disk type applied to every disk line. Options: General Purpose SSD V2, General Purpose SSD, High I/O.'),
                         ('B11', MODES, 'Drives the Total column of VMs_ON / VMs_OFF and the last cost table.'),
                         ('B12', ['No', 'Yes'], 'Customer decision: "Yes" adds the powered-off VMs (VMs_OFF) to every "Total in scope" line.')]:
    c = ws[addr]; c.fill, c.font = INPUT_FILL, BLUE; c.comment = Comment(note, 'Quotation')
    if opts:
        dv = DataValidation(type='list', formula1='"' + ','.join(opts) + '"', allow_blank=False)
        ws.add_data_validation(dv); dv.add(c)
INC = '$B$12'

colref = lambda sheet, c_: f'{sheet}!${c_}:${c_}'
WIN_ON = f'SUMIFS({colref("VMs_ON", "H")},{colref("VMs_ON", "F")},"Windows")'
WIN_OFF = f'SUMIFS({colref("VMs_OFF", "H")},{colref("VMs_OFF", "F")},"Windows")'
LIC_PRICE = f'INDEX(Price_List!$E:$E,MATCH("{WIN_LIC}",Price_List!$A:$A,0))'
LIC_ON = f'(ROUNDUP({WIN_ON}/8,0)*{LIC_PRICE})'
LIC_OFF = f'(ROUNDUP({WIN_OFF}/8,0)*{LIC_PRICE})'

def style_rows(r1, r2, ncols, total_rows, off_row):
    for rr in range(r1, r2 + 1):
        for j in range(1, ncols + 1):
            c = ws.cell(rr, j); c.border = BOX
            c.font = BOLD if rr in total_rows else BODY
            if rr in total_rows: c.fill = SUB_FILL
            if rr == off_row: c.fill, c.font = OFF_FILL, Font(name=ARIAL, size=10, italic=True)

def block(r, title, cols, site_parts, off_parts, money):
    """Rows: one per site (powered-on) · Powered-on total · Powered-off VMs (VMs_OFF) · Total in scope (adds OFF if B12=Yes)."""
    ws.cell(r, 1, title).font = BOLD
    header(ws, r + 1, 1, ['Site'] + cols); ws.row_dimensions[r + 1].height = 30
    r += 2; first = r
    n = len(cols)
    for site in SITES:
        ws.cell(r, 1, site)
        for j, f_ in enumerate(site_parts, start=2): ws.cell(r, j, f_(site, r))
        r += 1
    on_tot = r; ws.cell(r, 1, 'Powered-on total')
    for j in range(2, n + 2): ws.cell(r, j, f'=SUM({L(j)}{first}:{L(j)}{r - 1})')
    off = r + 1; ws.cell(off, 1, 'Powered-off VMs (VMs_OFF)')
    for j, f_ in enumerate(off_parts, start=2): ws.cell(off, j, f_(off))
    tot = r + 2; ws.cell(tot, 1, 'Total in scope (B12)')
    for j in range(2, n + 2): ws.cell(tot, j, f'={L(j)}{on_tot}+IF({INC}="Yes",{L(j)}{off},0)')
    style_rows(first, tot, n + 1, {on_tot, tot}, off)
    for rr in range(first, tot + 1):
        for j in range(2, n + 2): ws.cell(rr, j).number_format = money
    return tot + 3

# Totals by site
S_ON = lambda c_: (lambda site, r: f'=SUMIFS({colref("VMs_ON", c_)},{colref("VMs_ON", "A")},"{site}")')
r = block(14, 'Totals by site', ['VMs', 'vCPU', 'RAM (GiB)', 'Disk (TiB)', '# Disks'],
          [lambda site, r: f'=COUNTIFS({colref("VMs_ON", "A")},"{site}")', S_ON('H'), S_ON('I'),
           lambda site, r: f'=SUMIFS({colref("VMs_ON", "K")},{colref("VMs_ON", "A")},"{site}")/1024', S_ON('J')],
          [lambda r: f'=COUNTA(VMs_OFF!$B:$B)-1', lambda r: '=SUM(VMs_OFF!$H:$H)', lambda r: '=SUM(VMs_OFF!$I:$I)',
           lambda r: '=SUM(VMs_OFF!$K:$K)/1024', lambda r: '=SUM(VMs_OFF!$J:$J)'], '#,##0')

# Cost tables, one per billing mode
ws.cell(r, 1, 'Costs by billing mode (USD)').font = Font(name=ARIAL, size=12, bold=True)
r += 2
on_site = lambda c_: (lambda site, r: f'=SUMIFS({colref("VMs_ON", c_)},{colref("VMs_ON", "Z")},"{site}")')
lic_site = lambda mult: (lambda site, r: f'=IFERROR({LIC_ON}*SUMIFS({colref("VMs_ON", "H")},{colref("VMs_ON", "A")},"{site}",'
                                         f'{colref("VMs_ON", "F")},"Windows")/{WIN_ON},0){mult}')
tot_bcd = lambda *a: f'=B{a[-1]}+C{a[-1]}+D{a[-1]}'
for title, cc, dc, dlabel, mult in [
        ('Pay-per-use × 730 (USD per month)', 'O', 'T', 'Disk', ''),
        ('Monthly package (USD per month)', 'P', 'U', 'Disk', ''),
        ('1-year RI — monthly cost (USD per month)', 'Q', 'V', 'Disk (pay-per-use × 730)', ''),
        ('1-year RI — 12-month total (USD)', 'R', 'W', 'Disk (pay-per-use × 730 × 12)', '*12')]:
    r = block(r, title, ['Compute', dlabel, 'Windows license', 'Total'],
              [on_site(cc), on_site(dc), lic_site(mult), tot_bcd],
              [lambda rr, cc=cc: f'=SUM(VMs_OFF!${cc}:${cc})', lambda rr, dc=dc: f'=SUM(VMs_OFF!${dc}:${dc})',
               lambda rr, mult=mult: f'=IFERROR({LIC_OFF},0){mult}', tot_bcd], '$#,##0')
sel_mult = f'*IF($B$11="{MODES[3]}",12,1)'
r = block(r, 'Total in the billing mode selected in B11 (USD)', ['Compute + disk', 'Windows license', 'Total'],
          [lambda site, rr: f'=SUMIFS({colref("VMs_ON", "X")},{colref("VMs_ON", "A")},"{site}")', lic_site(sel_mult),
           lambda site, rr: f'=B{rr}+C{rr}'],
          [lambda rr: '=SUM(VMs_OFF!$X:$X)', lambda rr: f'=IFERROR({LIC_OFF},0){sel_mult}', lambda rr: f'=B{rr}+C{rr}'], '$#,##0')
ws.cell(r - 2, 1, 'With RI, disks are billed pay-per-use (RI cannot be combined with yearly disks). '
                  'Windows packs are counted separately for powered-on and powered-off VMs.').font = NOTE

# OS breakdown
r += 1
ws.cell(r, 1, 'VMs by OS family').font = BOLD
header(ws, r + 1, 1, ['OS Family', 'OS Flag'] + [f'{s} (on)' for s in SITES] + ['Powered-on total', 'Powered-off'])
r += 2; ostart = r
ff = C.Counter((v['fam'], v['flag']) for v in vms)
nS = len(SITES)
for fam, flag in sorted(ff, key=lambda k: -ff[k]):
    ws.cell(r, 1, fam); ws.cell(r, 2, flag)
    for j, site in enumerate(SITES, start=3):
        ws.cell(r, j, f'=COUNTIFS({colref("VMs_ON", "A")},"{site}",{colref("VMs_ON", "F")},"{fam}",{colref("VMs_ON", "G")},"{flag}")')
    ws.cell(r, 3 + nS, f'=SUM(C{r}:{L(2 + nS)}{r})')
    ws.cell(r, 4 + nS, f'=COUNTIFS({colref("VMs_OFF", "F")},"{fam}",{colref("VMs_OFF", "G")},"{flag}")')
    r += 1
ws.cell(r, 1, 'Total')
for j in range(3, 5 + nS): ws.cell(r, j, f'=SUM({L(j)}{ostart}:{L(j)}{r - 1})')
style_rows(ostart, r, 4 + nS, {r}, None)
for rr in range(ostart, r + 1): ws.cell(rr, 2).alignment = CENTER

r += 2
ws.cell(r, 1, 'Legend').font = BOLD
for i, t in enumerate([
        'VMs_ON / VMs_OFF: one line per disk; VM-level columns are merged across the VM\'s disk lines. VMs_OFF counts only when B12 = Yes.',
        'Price_List: Huawei list prices in USD (X1 flavors, flavors mapped for VMs above X1 limits, EVS disks, Windows license).',
        'Target Flavor = cheapest X1 with vCPU and RAM >= the VM; VMs above X1 limits use the mapping in No_X1_Fit_Specs.xlsx, explained in Notes.',
        'Prices are INDEX/MATCH lookups on Price_List. 1-year RI = No Upfront; no 3-year pricing.',
        'Disks: capacity price only (no IOPS/throughput data). With RI, disks are billed pay-per-use. Disk costs use the allocated size.',
        'Windows license: Datacenter 8-core packs = total Windows cores ÷ 8, rounded up; split between sites by Windows cores; '
        'not in the VM Total column.',
        'OS Flag: EOL = end of life · Licensed = OS license cost (Windows, RHEL, SUSE) · OK = free distro.',
        'Environment is inferred from network names — "Unclassified" needs customer confirmation.'], start=1):
    ws.cell(r + i, 1, t).font = BODY

# ---------- Price_List ----------
ps = wb.create_sheet('Price_List')
ps['A1'] = f'Huawei Cloud {meta["region"]} — list prices in USD'; ps['A1'].font = Font(name=ARIAL, size=12, bold=True)
ps['A2'] = (f'Source: Huawei Cloud price calculator (huaweicloud.com/intl/en-us/pricing/calculator.html, #/ecs and #/evs), '
            f'retrieved {meta["retrieved"]}. Blue = list price · black = formula · yellow = to fill in. List prices, no discounts.')
ps['A2'].font = NOTE
P4, P2 = '#,##0.0000', '#,##0.00'
def cell(r, c, v, fmt_=None, font=BODY):
    x = ps.cell(r, c, v); x.border = BOX; x.font = font
    if fmt_: x.number_format = fmt_
    return x

r = 4
ps.cell(r, 1, 'ECS — X1 family (Linux image), all flavors' + (' + flavors mapped for VMs above X1 limits (at the end)' if flv_extra else '')).font = BOLD
header(ps, r + 1, 1, ['Flavor', 'vCPU', 'RAM (GiB)', 'Pay-per-use (USD/hour)', 'Pay-per-use × 730 (USD/month)',
                      'Monthly package (USD/month)', '1-year RI No Upfront (USD/month)', '1-year RI effective (USD/hour)',
                      '1-year RI total (USD, 12 months)'], [34, 7, 10, 14, 16, 15, 16, 15, 16])
ps.cell(r + 1, 7).comment = Comment('Reserved Instance, Standard, No Upfront — the only RI payment option the calculator lists for these flavors.', 'Quotation')
r += 2; first = r
for spec, e in (sorted(x1.items(), key=lambda kv: (kv[1]['vcpu'], kv[1]['ram'])) +
                sorted(flv_extra.items(), key=lambda kv: (kv[0].split('.')[0], kv[1]['vcpu'], kv[1]['ram']))):
    cell(r, 1, spec); cell(r, 2, e['vcpu']); cell(r, 3, e['ram'], '#,##0.##')
    cell(r, 4, e.get('hour'), P4, BLUE); cell(r, 5, f'=IF(D{r}="","",D{r}*730)', P2)
    cell(r, 6, e.get('monthly'), P2, BLUE)
    cell(r, 7, e.get('1y_month'), P2, BLUE); cell(r, 8, e.get('1y_hour'), P4, BLUE)
    cell(r, 9, f'=IF(G{r}="","",G{r}*12)', P2)
    r += 1
ps.auto_filter.ref = f'A{first - 1}:I{r - 1}'

ev = {p['resourceSpecCode']: {pl['billingMode']: pl.get('amount') for pl in p['planList']} for p in evs['product']['ebs_volume']}
r += 2
ps.cell(r, 1, 'EVS — disk prices (per GB)').font = BOLD
header(ps, r + 1, 1, ['Disk type', 'Calculator code', 'Pay-per-use (USD/GB-hour)', 'Pay-per-use × 730 (USD/GB-month)',
                      'Monthly package (USD/GB-month)', '1-year package (USD/GB-year)', '1-year package ÷ 12 (USD/GB-month)', 'Notes'])
r += 2
for name, code, note in [('General Purpose SSD V2', 'GPSSD2.storage', 'Capacity only. Provisioned IOPS and throughput are billed separately '
                                                                        'but not quoted: RVTools has no IOPS/throughput data.'),
                         ('General Purpose SSD', 'GPSSD', 'Capacity'), ('High I/O', 'SAS', 'Capacity')]:
    pr = ev[code]
    cell(r, 1, name); cell(r, 2, code)
    cell(r, 3, pr.get('ONDEMAND'), '0.000000000', BLUE); cell(r, 4, f'=IF(C{r}="","",C{r}*730)', '0.000000')
    cell(r, 5, pr.get('MONTHLY'), P4, BLUE); cell(r, 6, pr.get('YEARLY'), P4, BLUE)
    cell(r, 7, f'=IF(F{r}="","",F{r}/12)', P4); cell(r, 8, note)
    r += 1
ps.cell(r, 1, 'With RI compute, disks are billed pay-per-use (column D). Yearly packages (columns F–G) are for reference only.').font = NOTE

r += 3
ps.cell(r, 1, 'OS licenses').font = BOLD
header(ps, r + 1, 1, ['License', 'Unit', 'Price (BRL/month)', 'Exchange rate (BRL per USD)', 'Price (USD/month)', 'Notes'])
r += 2
cell(r, 1, WIN_LIC); cell(r, 2, '8-core pack')
c = cell(r, 3, A.win_license_brl, '"R$ "#,##0.00', BLUE)
if A.win_license_brl is None: c.fill = INPUT_FILL
cell(r, 4, FX, '0.0000', BLUE)
cell(r, 5, f'=IFERROR(C{r}/D{r},"")', P2)
cell(r, 6, f'Price per 8-core pack per month (1-year term), source: {A.win_license_source}. '
           f'Rate: Huawei Cloud calculator USD->BRL, effective {meta.get("fx_effective")}.')
for c_, w in zip('ABCDEFGH', [34, 18, 16, 18, 16, 16, 18, 60]):
    ps.column_dimensions[c_].width = max(ps.column_dimensions[c_].width or 0, w)

cs = 11
ps.cell(4, cs, 'Reference: vCPU / RAM sizes in scope').font = BOLD
header(ps, 5, cs, ['vCPU', 'RAM (GiB)', 'VMs ON', 'VMs OFF'], [8, 10, 9, 9])
sz = C.Counter((v['vcpu'], v['ram'], v['state']) for v in vms)
for i, (a, b) in enumerate(sorted({(a, b) for a, b, _ in sz}), start=6):
    for j, val in enumerate([a, b, sz[(a, b, 'ON')], sz[(a, b, 'OFF')]]):
        c = ps.cell(i, cs + j, val); c.font, c.border = BODY, BOX
ps.freeze_panes = 'B6'

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)

# ---------- No_X1_Fit_Specs.xlsx (keeps the user's edits; appends new specs with a suggestion) ----------
if specs:
    if os.path.exists(MAP_FILE):
        mw = load_workbook(MAP_FILE); m = mw.active
        rr = 5
        while m.cell(rr, 1).value not in (None, 'Total'): rr += 1
        if new_specs:
            m.delete_rows(rr, 2)
    else:
        mw = Workbook(); m = mw.active; m.title = 'No_X1_Fit_Specs'
        m['A1'] = f'VM specifications with no X1 flavor (X1 max: {X1_MAX[0]} vCPU / {fmt(X1_MAX[1])} GiB)'
        m['A1'].font = Font(name=ARIAL, size=12, bold=True)
        m['A2'] = ('Column E = flavor used in the quotation, pre-filled with the cheapest C7n/M7n that fits. '
                   'Edit it (code like c7n.6xlarge.2, or "m7n 32 vCPU 256 GB") and re-run build_quote.py to apply.')
        m['A2'].font = NOTE
        header(m, 4, 1, ['vCPU', 'RAM (GiB)', 'VMs ON', 'VMs OFF', 'Mapped flavor (edit)', 'Note'], [10, 10, 10, 10, 22, 50])
        rr = 5
    if new_specs or not os.path.exists(MAP_FILE):
        for s in new_specs:
            k_on, k_off = no_fit[(s[0], s[1], 'ON')], no_fit[(s[0], s[1], 'OFF')]
            for j, val in enumerate([s[0], s[1], k_on, k_off], start=1):
                c = m.cell(rr, j, val); c.font, c.border, c.alignment = BODY, BOX, CENTER
            c = m.cell(rr, 5, manual_map.get(s)); c.fill, c.font, c.border = INPUT_FILL, BLUE, BOX
            m.cell(rr, 6, f'suggested {meta["retrieved"]}: cheapest C7n/M7n that fits').font = NOTE
            rr += 1
        m.cell(rr, 1, 'Total').font = BOLD
        for j in (3, 4):
            c = m.cell(rr, j, f'=SUM({L(j)}5:{L(j)}{rr - 1})'); c.font, c.border, c.alignment = BOLD, BOX, CENTER
        m.freeze_panes = 'A5'; mw.calculation.fullCalcOnLoad = True
        mw.save(MAP_FILE)

# ---------- facts for the ADR ----------
def tot(rows):
    return dict(vms=len(rows), vcpu=sum(v['vcpu'] for v in rows), ram_gib=round(sum(v['ram'] for v in rows)),
                disk_tib=round(sum(s for v in rows for _, s in v['disks']) / 1024, 1), disks=sum(len(v['disks']) for v in rows))
facts = dict(customer=CUSTOMER, workbook=OUT, sources=[p for p, _ in sources], sites=SITES, excluded=dict(excluded),
             on=tot(ON), off=tot(OFF), on_by_site={s: tot([v for v in ON if v['site'] == s]) for s in SITES},
             os_on=C.Counter(v['os'] for v in ON).most_common(), os_off=C.Counter(v['os'] for v in OFF).most_common(),
             fam_flag_on=[[f'{a} | {b}', n] for (a, b), n in C.Counter((v['fam'], v['flag']) for v in ON).most_common()],
             env_on=C.Counter(v['env'] for v in ON).most_common(), tools_os_missing=sum(1 for v in vms if not v['tools_os']),
             windows_cores_on=sum(v['vcpu'] for v in ON if v['fam'] == 'Windows'),
             windows_cores_off=sum(v['vcpu'] for v in OFF if v['fam'] == 'Windows'),
             x1_max=X1_MAX, no_x1_fit=[dict(vcpu=a, ram=b, on=no_fit[(a, b, 'ON')], off=no_fit[(a, b, 'OFF')], flavor=manual_map.get((a, b)))
                                      for a, b in specs],
             unpriced_vms=sum(1 for v in vms if pick_flavor(v['vcpu'], v['ram']) == 'No X1 fit'),
             prices=meta, fx_rate=FX, win_license_brl=A.win_license_brl, disk_type=A.disk_type, include_off=A.include_off)
json.dump(facts, open(os.path.join(OUT_DIR, 'quote_facts.json'), 'w'), indent=1, default=str)
print(json.dumps({k: facts[k] for k in ('on', 'off', 'excluded', 'sites', 'no_x1_fit', 'unpriced_vms', 'windows_cores_on')}, default=str))
print('wrote', OUT)
