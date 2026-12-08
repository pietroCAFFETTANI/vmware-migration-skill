"""Build the Huawei Cloud IaaS quotation workbook from one or more RVTools exports.

Usage:
  python build_quote.py --rvtools FILE[::SITE] [--rvtools FILE2[::SITE2]] --customer NAME [--project NAME] --out-dir DIR --prices-dir DIR
                        --family X1 --modes payg,monthly,ri1 [--disk-type "General Purpose SSD V2"]
                        [--plan-json fit_plan.json --plan-key A] [--map "24x48=c7n.6xlarge.2" ...] [--plan-label TEXT]
                        [--win-license-brl 1240.25] [--win-license-source TEXT] [--fx-rate 5.22]
                        [--include-off No|Yes] [--total-mode ri1] [--allow-unpriced]

Every VM gets the cheapest flavor of the base family (--family) with vCPU >= and RAM >= the VM, ranked by the
first billing mode. VM specs listed in --map (the plan the user accepted from fit_plan.py) use that flavor instead.
A spec with no base-family fit and no --map stops the build (run fit_plan.py), unless --allow-unpriced.

Outputs in --out-dir:
  <Customer>_<Project>_VMware_Quotation.xlsx   Summary / VMs_ON / VMs_OFF / Price_List (+ hidden _config)
  quote_facts.json                   numbers for the ADR
"""
import argparse, os, re, json, shutil, tempfile, datetime, collections as C
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter as L
from rvtools_common import (load_inventory, load_prices, parse_catalog, family, cheapest_fit, monthly_price, oversize,
                            parse_maps, spec_key, disk_prices, MODES, MODE_ORDER, DISK_TYPES, DEFAULT_DISK, REGIONS)

ap = argparse.ArgumentParser()
ap.add_argument('--rvtools', action='append', required=True, help='RVTools xlsx, optionally FILE::SITE_LABEL')
ap.add_argument('--customer', required=True)
ap.add_argument('--project', default='', help='project name (optional): goes in the file name and the title')
ap.add_argument('--out-dir', required=True)
ap.add_argument('--prices-dir', required=True, help='folder written by fetch_prices.py')
ap.add_argument('--family', required=True, help='base ECS family, e.g. X1, S7n, C7n')
ap.add_argument('--modes', required=True, help='billing modes to quote, comma separated: ' + ','.join(MODE_ORDER))
ap.add_argument('--disk-type', default=DEFAULT_DISK, choices=list(DISK_TYPES))
ap.add_argument('--map', action='append', default=[], help='accepted plan: VCPUxRAM=flavor (from fit_plan.py)')
ap.add_argument('--plan-label', default='', help='name of the accepted plan, shown in Notes and Summary')
ap.add_argument('--plan-json', help='plans file written by fit_plan.py --json')
ap.add_argument('--plan-key', help='accepted plan in --plan-json (A, B, C); --map entries override it')
ap.add_argument('--win-license-brl', type=float, default=None,
                help='Windows Server Datacenter 8-core pack price in BRL per month (blank = fill in Price_List later)')
ap.add_argument('--win-license-source', default='customer/partner license quote')
ap.add_argument('--fx-rate', type=float, default=None, help='BRL per USD (default: Huawei calculator rate from meta.json)')
ap.add_argument('--include-off', default='No', choices=['No', 'Yes'], help='default of the "include powered-off" switch')
ap.add_argument('--total-mode', default=None, help='billing mode shown by default in the VM Total column / KPI')
ap.add_argument('--allow-unpriced', action='store_true', help='leave specs with no fit and no --map unpriced instead of stopping')
A = ap.parse_args()

# ------------------------------------------------------------------ inputs
SEL = [m.strip() for m in A.modes.split(',') if m.strip()]
if not SEL or any(m not in MODES for m in SEL): raise SystemExit(f'--modes: choose from {MODE_ORDER}')
SEL = [m for m in MODE_ORDER if m in SEL]            # canonical order in the workbook
RANK = [m.strip() for m in A.modes.split(',') if m.strip()]   # first mode given ranks the flavors
TOTAL_MODE = A.total_mode or ('ri1' if 'ri1' in SEL else SEL[0])
if TOTAL_MODE not in SEL: raise SystemExit('--total-mode must be one of --modes')

CUSTOMER, OUT_DIR = A.customer, A.out_dir
os.makedirs(OUT_DIR, exist_ok=True)
PROJECT = A.project.strip()
SLUG = '_'.join(re.sub(r'[^A-Za-z0-9-]+', '_', x).strip('_') for x in (CUSTOMER, PROJECT) if x)
OUT = os.path.join(OUT_DIR, f'{SLUG}_VMware_Quotation.xlsx')
WIN_LIC = 'Windows Server 2025 Datacenter - 8 Core License Pack (1-year term)'

sources = [(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools]
vms, excluded = load_inventory(sources)
ON = [v for v in vms if v['state'] == 'ON']
OFF = [v for v in vms if v['state'] == 'OFF']
SITES = sorted({v['site'] for v in ON}) or ['Site']

ecs, evs, meta = load_prices(A.prices_dir)
REGION = meta['region']; REGION_NAME = meta.get('region_name') or REGIONS.get(REGION, REGION)
FX = A.fx_rate or meta['fx_rate']
cat = parse_catalog(ecs)
base = family(cat, A.family)
if not base: raise SystemExit(f'--family {A.family}: not sold in {REGION}. Run options.py to see the families of the region.')
BASE = next(iter(base.values()))['series']
BASE_TYPE = next(iter(base.values()))['type']
missing = [m for m in SEL if not any(monthly_price(e, m) for e in base.values())]
if missing: raise SystemExit(f'{BASE} has no {missing} price in {REGION}; pick other modes or another family.')
DISKS = disk_prices(evs)
if A.disk_type not in DISKS: raise SystemExit(f'--disk-type {A.disk_type!r} is not sold in {REGION}: {list(DISKS)}')

MAP = {}
if A.plan_json:
    plans = {p['key']: p for p in json.load(open(A.plan_json))['plans']}
    if A.plan_key not in plans: raise SystemExit(f'--plan-key must be one of {sorted(plans)}')
    MAP.update(parse_maps(plans[A.plan_key]['maps']))
    A.plan_label = A.plan_label or f'Plan {A.plan_key} - {plans[A.plan_key]["name"]}'
MAP.update(parse_maps(A.map))
for s, k in MAP.items():
    if k not in cat: raise SystemExit(f'--map {spec_key(*s)}={k}: flavor not in the {REGION} price list')
    if cat[k]['vcpu'] < s[0] or cat[k]['ram'] + 1e-6 < s[1]:
        raise SystemExit(f'--map {spec_key(*s)}={k}: flavor ({cat[k]["vcpu"]} vCPU / {cat[k]["ram"]:g} GiB) is smaller than the VM')
    nop = [m for m in SEL if not monthly_price(cat[k], m)]
    if nop: raise SystemExit(f'--map {spec_key(*s)}={k}: no {nop} price for this flavor in {REGION}')
BASE_PICK = {s: cheapest_fit(base, *s, RANK) for s in {(v['vcpu'], v['ram']) for v in vms}}
unfit = sorted(s for s, k in BASE_PICK.items() if k is None and s not in MAP)
if unfit and not A.allow_unpriced:
    raise SystemExit(f'{len(unfit)} VM spec(s) have no {BASE} flavor and no --map: {[spec_key(*s) for s in unfit]}. '
                     'Run fit_plan.py, agree a plan with the user, then pass its --map arguments.')
fmt = lambda x: f'{x:g}'
BASE_MAX = (max(e['vcpu'] for e in base.values()), max(e['ram'] for e in base.values()))


def pick(v):
    s = (v['vcpu'], v['ram'])
    return MAP.get(s) or BASE_PICK[s] or 'No fit'


def observation(v, fl):
    s = (v['vcpu'], v['ram'])
    if fl == 'No fit':
        return (f'ATTENTION - not priced: no {BASE} flavor fits {fmt(s[0])} vCPU / {fmt(s[1])} GiB '
                f'(largest {BASE}: {BASE_MAX[0]} vCPU / {fmt(BASE_MAX[1])} GiB) and no plan was accepted for it.')
    e = cat[fl]; lines = []
    if s in MAP:
        bp = BASE_PICK[s]
        why = (f'no {BASE} flavor fits (largest {BASE}: {BASE_MAX[0]} vCPU / {fmt(BASE_MAX[1])} GiB, or no flavor with this vCPU:RAM)'
               if bp is None else f'{BASE} fits only as {bp} ({base[bp]["vcpu"]} vCPU / {fmt(base[bp]["ram"])} GiB)')
        lines.append(f'Outside the base family: {why}. Mapped to {fl} ({e["vcpu"]} vCPU / {fmt(e["ram"])} GiB, {e["series"]}, '
                     f'{e["type"]})' + (f' per the accepted plan "{A.plan_label}".' if A.plan_label else '.'))
    over = [(n, h, w) for n, h, w in [('vCPU', e['vcpu'], s[0]), ('RAM', e['ram'], s[1])] if w and h > w + 1e-6]
    big = any(h / w >= 2 for _, h, w in over)
    if not lines and not big:
        return None
    for n, h, w in over:
        u = '' if n == 'vCPU' else ' GiB'
        lines.append(f'{n} oversized: {fmt(w)}{u} -> {fmt(h)}{u} (+{fmt(round(h - w, 2))}{u}, {h / w:.1f}x).')
    if big:
        lines.insert(0, 'ATTENTION - flavor far above the VM:')
        lines.append(f'{e["series"]} has no closer size (fixed vCPU:RAM ratios or minimum size); review with the customer '
                     '(right-size the VM or pick another family) before final pricing.')
    elif not over:
        lines.append('Exact match: no oversizing.')
    return ' '.join(lines)


# ------------------------------------------------------------------ styles
F = 'Arial'
RED, DARK, GREY, LIGHT, BAND = 'C7000B', '262626', '595959', 'F2F2F2', 'FAFAFA'
fill = lambda c: PatternFill('solid', fgColor=c)
font = lambda size=10, bold=False, color='000000', italic=False: Font(name=F, size=size, bold=bold, color=color, italic=italic)
BODY, BOLD, NOTE = font(), font(bold=True), font(9, italic=True, color=GREY)
BLUE = font(color='0000FF'); WHITE_B = font(bold=True, color='FFFFFF')
hair = Side(style='thin', color='D9D9D9'); BOX = Border(left=hair, right=hair, top=hair, bottom=hair)
TOP2 = Border(left=hair, right=hair, top=Side(style='medium', color=DARK), bottom=hair)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=False)
WRAP = Alignment(horizontal='left', vertical='top', wrap_text=True)
INPUT_FILL, MAPPED_FILL, OFF_FILL, TOTAL_FILL = fill('FFF2CC'), fill('FDE9E7'), fill(LIGHT), fill('E7E6E6')
MONEY, MONEY0 = '#,##0.00', '$#,##0'


def header(ws, r, c, labels, widths=None, color=DARK, height=None):
    for j, lab in enumerate(labels):
        cell = ws.cell(r, c + j, lab)
        cell.fill, cell.font, cell.border, cell.alignment = fill(color), WHITE_B, BOX, CENTER
        if widths: ws.column_dimensions[L(c + j)].width = widths[j]
    if height: ws.row_dimensions[r].height = height


def section(ws, r, text, width=8):
    c = ws.cell(r, 1, text); c.font = font(12, True, RED)
    for j in range(1, width + 1):
        ws.cell(r, j).border = Border(bottom=Side(style='medium', color=RED))


wb = Workbook()
summary = wb.active; summary.title = 'Summary'
MODE_LABELS = [MODES[m]['label'] for m in SEL]

# ------------------------------------------------------------------ Price_List (first: VM sheets look prices up here)
ps = wb.create_sheet('Price_List')
FLV_COLS = {'payg': 'G', 'monthly': 'H', 'yearly': 'J', 'ri1': 'K', 'ri3': 'L'}       # USD per month per mode
DISK_COLS = {'payg': 'D', 'monthly': 'E', 'yearly': 'G'}                              # USD per GB-month per basis
P4, P2 = '#,##0.0000', '#,##0.00'


def pcell(r, c, v, fmt_=None, f_=BODY):
    x = ps.cell(r, c, v); x.border, x.font = BOX, f_
    if fmt_: x.number_format = fmt_
    return x


ps.sheet_view.showGridLines = False
ps.merge_cells('A1:L1')
ps['A1'] = f'Huawei Cloud {REGION_NAME} ({REGION}) - list prices in USD'
ps['A1'].font, ps['A1'].fill, ps['A1'].alignment = font(14, True, 'FFFFFF'), fill(RED), LEFT
ps.row_dimensions[1].height = 26
ps['A2'] = (f'Source: Huawei Cloud price calculator (huaweicloud.com/intl/en-us/pricing/calculator.html, #/ecs and #/evs), retrieved '
            f'{meta["retrieved"]}. Blue = list price - black = formula - yellow = to fill in. No discounts.')
ps['A2'].font = NOTE
r = 4
extra = {k: cat[k] for k in sorted(set(MAP.values()) - set(base))}
section(ps, r, f'ECS flavors - base family {BASE} ({len(base)} flavors)' + (f' + {len(extra)} mapped flavor(s) at the end' if extra else ''), 12)
header(ps, r + 1, 1, ['Flavor', 'Family', 'Type', 'vCPU', 'RAM (GiB)', 'Pay-per-use (USD/hour)', 'Pay-per-use x 730 (USD/month)',
                      'Monthly package (USD/month)', 'Yearly package (USD/year)', 'Yearly package / 12 (USD/month)',
                      '1-year RI No Upfront (USD/month)', '3-year RI No Upfront (USD/month)'],
       [24, 14, 22, 12, 12, 14, 14, 14, 14, 14, 14, 14], height=42)
r += 2; flv_first = r
for k, e in (sorted(base.items(), key=lambda kv: (kv[1]['vcpu'], kv[1]['ram'])) +
             sorted(extra.items(), key=lambda kv: (kv[1]['series'], kv[1]['vcpu'], kv[1]['ram']))):
    pcell(r, 1, k, f_=BOLD if k in extra else BODY); pcell(r, 2, e['series']); pcell(r, 3, e['type'])
    pcell(r, 4, e['vcpu']); pcell(r, 5, e['ram'], 'General')
    pcell(r, 6, e.get('payg'), P4, BLUE); pcell(r, 7, f'=IF(F{r}="","",F{r}*730)', P2)
    pcell(r, 8, e.get('monthly'), P2, BLUE); pcell(r, 9, e.get('yearly'), P2, BLUE)
    pcell(r, 10, f'=IF(I{r}="","",I{r}/12)', P2)
    pcell(r, 11, e.get('ri1'), P2, BLUE); pcell(r, 12, e.get('ri3'), P2, BLUE)
    if k in extra:
        for j in range(1, 13): ps.cell(r, j).fill = MAPPED_FILL
    elif (r - flv_first) % 2:
        for j in range(1, 13): ps.cell(r, j).fill = fill(BAND)
    r += 1
ps.auto_filter.ref = f'A{flv_first - 1}:L{r - 1}'

r += 2
section(ps, r, 'EVS disks - price per GB', 12)
header(ps, r + 1, 1, ['Disk type', 'Calculator code', 'Pay-per-use (USD/GB-hour)', 'Pay-per-use x 730 (USD/GB-month)',
                      'Monthly package (USD/GB-month)', 'Yearly package (USD/GB-year)', 'Yearly / 12 (USD/GB-month)', 'Notes'], height=56)
ps.merge_cells(start_row=r + 1, start_column=8, end_row=r + 1, end_column=12)
r += 2
for name, d in DISKS.items():
    pcell(r, 1, name, f_=BOLD if name == A.disk_type else BODY); pcell(r, 2, d['code'])
    pcell(r, 3, d['payg'], '0.000000000', BLUE); pcell(r, 4, f'=IF(C{r}="","",C{r}*730)', '0.0000')
    pcell(r, 5, d.get('monthly'), P4, BLUE); pcell(r, 6, d.get('yearly'), P4, BLUE)
    pcell(r, 7, f'=IF(F{r}="","",F{r}/12)', P4); pcell(r, 8, DISK_TYPES[name][1])
    ps.merge_cells(start_row=r, start_column=8, end_row=r, end_column=12)
    r += 1
ps.cell(r, 1, 'With RI compute, disks are billed pay-per-use (column D): RI cannot be combined with yearly disks.').font = NOTE

r += 3
section(ps, r, 'OS licenses', 12)
header(ps, r + 1, 1, ['License', 'Unit', 'Price (BRL/month)', 'Exchange rate (BRL per USD)', 'Price (USD/month)', 'Notes'], height=44)
ps.merge_cells(start_row=r + 1, start_column=6, end_row=r + 1, end_column=12)
r += 2
pcell(r, 1, WIN_LIC); ps.cell(r, 1).alignment = Alignment(wrap_text=True, vertical='center'); ps.row_dimensions[r].height = 40
pcell(r, 2, '8-core pack')
c = pcell(r, 3, A.win_license_brl, '"R$ "#,##0.00', BLUE)
if A.win_license_brl is None: c.fill = INPUT_FILL
pcell(r, 4, FX, '0.0000', BLUE); pcell(r, 5, f'=IFERROR(C{r}/D{r},"")', P2)
pcell(r, 6, f'Per 8-core pack per month (1-year term), source: {A.win_license_source}. '
            f'Rate: Huawei Cloud calculator USD->BRL, effective {meta.get("fx_effective")}.')
ps.merge_cells(start_row=r, start_column=6, end_row=r, end_column=12)
ps.cell(r, 6).alignment = Alignment(wrap_text=True, vertical='center')

cs = 14
ps.cell(4, cs, 'VM sizes in scope').font = font(12, True, RED)
header(ps, 5, cs, ['vCPU', 'RAM (GiB)', 'VMs ON', 'VMs OFF', 'Flavor'], [8, 10, 9, 9, 22], height=42)
sz = C.Counter((v['vcpu'], v['ram'], v['state']) for v in vms)
for i, (a, b) in enumerate(sorted({(a, b) for a, b, _ in sz}), start=6):
    for j, val in enumerate([a, b, sz[(a, b, 'ON')], sz[(a, b, 'OFF')], MAP.get((a, b)) or BASE_PICK[(a, b)] or 'No fit']):
        c = ps.cell(i, cs + j, val); c.font, c.border = BODY, BOX
        if (a, b) in MAP: c.fill = MAPPED_FILL
ps.freeze_panes = 'B6'
ps.sheet_properties.tabColor = '7F7F7F'

# ------------------------------------------------------------------ VM sheets
nm = len(SEL)
COL = {}
info = ['Site', 'VM', 'VM UUID', 'Environment', 'OS', 'OS Family', 'OS Flag', 'vCPU', 'RAM (GiB)', '# Disks', 'Total Disk (GiB)']
info_w = [14, 30, 38, 13, 40, 13, 9, 7, 9, 8, 11]
comp = ['Target Flavor', 'Flavor vCPU', 'Flavor RAM (GiB)'] + [f'Compute {MODES[m]["short"]} (USD/month)' for m in SEL]
comp_w = [18, 8, 9] + [13] * nm
disk = ['Disk', 'Disk Size (GiB)', 'Disk Type'] + [f'Disk {MODES[m]["short"]} (USD/month)' for m in SEL]
disk_w = [9, 10, 23] + [13] * nm
tail = ['Total (USD/month) - mode from Summary', 'Notes', 'Site (helper)']
tail_w = [16, 90, 8]
VM_COLS = info + comp + disk + tail
VM_W = info_w + comp_w + disk_w + tail_w
for i, n in enumerate(VM_COLS, start=1): COL[n] = i
C_FLV = COL['Target Flavor']; C_COMP = {m: C_FLV + 3 + i for i, m in enumerate(SEL)}
C_DISK = COL['Disk']; C_DSIZE = C_DISK + 1; C_DTYPE = C_DISK + 2; C_DCOST = {m: C_DTYPE + 1 + i for i, m in enumerate(SEL)}
C_TOT, C_NOTE, C_HELP = COL[tail[0]], COL['Notes'], COL['Site (helper)']
MERGED = list(range(1, C_DISK)) + [C_TOT, C_NOTE]
GROUPS = [('VM (from RVTools)', 1, len(info), GREY), ('Huawei Cloud compute', C_FLV, C_FLV + len(comp) - 1, RED),
          ('Disks (EVS)', C_DISK, C_DISK + len(disk) - 1, '7F7F7F'), ('Total', C_TOT, C_TOT, DARK),
          ('', C_NOTE, C_HELP, GREY)]
plk = lambda col, key: f'INDEX(Price_List!${col}:${col},MATCH({key},Price_List!$A:$A,0))'
CHOOSE_ARR = '{' + ','.join(f'"{x}"' for x in MODE_LABELS) + '}'
HDR = 2   # header row; data starts at 3
COMMENTS = {
    'Environment': 'Inferred from the VM network (port group) / anti-affinity rule name: DMZ, PRD, HOMOLOG/HLG/STG, DESENV/DEV, DEMO. "Unclassified" = no marker; confirm with the customer.',
    'OS': 'OS according to VMware Tools; falls back to the VM configuration file when Tools data is missing.',
    'OS Flag': 'EOL = end of life (CentOS, Windows Server 2003/2008/2012, RHEL 6/7, Debian 9/10, 32-bit). Licensed = OS with license cost (Windows, RHEL, SUSE). OK = free distro.',
    'Total Disk (GiB)': 'Sum of the VM disk capacities (vDisk tab). Allocated size, not space used inside the guest.',
    'Target Flavor': f'Cheapest {BASE} flavor with vCPU and RAM >= the VM (ranked by {MODES[RANK[0]]["label"]}). Red fill = outside the base family, '
                     'from the accepted plan (see Notes). Written as a value: overwrite it to change the target; prices follow.',
    'Disk Type': 'Linked to the default disk type (Summary input). Overwrite per disk if needed; must match a disk type in Price_List.',
    tail[0]: 'Compute + all disks of the VM, per month, in the billing mode chosen in Summary (BillingMode). '
             'Windows license not included (see Summary).',
    'Site (helper)': 'Helper: site repeated on every disk line so Summary can total disk costs.'}
for m in SEL:
    if MODES[m]['disk'] == 'payg' and m.startswith('ri'):
        COMMENTS[f'Disk {MODES[m]["short"]} (USD/month)'] = 'RI compute: disks billed pay-per-use (RI cannot be combined with yearly disks).'


def write_vm_sheet(name, rows):
    ws = wb.create_sheet(name)
    for title, c1, c2, color in GROUPS:
        if c2 > c1: ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        c = ws.cell(1, c1, title); c.font, c.fill, c.alignment = font(11, True, 'FFFFFF'), fill(color), CENTER
        for j in range(c1, c2 + 1): ws.cell(1, j).fill = fill(color)
    ws.row_dimensions[1].height = 20
    header(ws, HDR, 1, VM_COLS, VM_W, height=44)
    r = HDR + 1
    for idx, v in enumerate(sorted(rows, key=lambda x: (x['site'], x['fam'], (x['vm'] or '').lower()))):
        dl = v['disks'] or [('(no disk)', 0.0)]
        n, last = len(dl), r + len(dl) - 1
        for j, val in enumerate([v['site'], v['vm'], v['uuid'], v['env'], v['os'], v['fam'], v['flag'], v['vcpu'], v['ram'],
                                 len(v['disks']), round(sum(s for _, s in v['disks']), 2)], start=1):
            ws.cell(r, j, val)
        fl = pick(v)
        ws.cell(r, C_FLV, fl)
        ws.cell(r, C_FLV + 1, f'=IFERROR({plk("D", f"${L(C_FLV)}{r}")},"")')
        ws.cell(r, C_FLV + 2, f'=IFERROR({plk("E", f"${L(C_FLV)}{r}")},"")')
        obs = observation(v, fl)
        if obs: ws.cell(r, C_NOTE, obs)
        for m in SEL:
            ws.cell(r, C_COMP[m], f'=IFERROR({plk(FLV_COLS[m], f"${L(C_FLV)}{r}")},"")')
        for k, (lab, size) in enumerate(dl):
            rr = r + k
            ws.cell(rr, C_DISK, lab); ws.cell(rr, C_DSIZE, round(size, 2))
            ws.cell(rr, C_DTYPE, '=DiskType')
            for m in SEL:
                ws.cell(rr, C_DCOST[m], f'=IFERROR(${L(C_DSIZE)}{rr}*{plk(DISK_COLS[MODES[m]["disk"]], f"${L(C_DTYPE)}{rr}")},"")')
            ws.cell(rr, C_HELP, v['site'])
        parts = ','.join(f'{L(C_COMP[m])}{r}+SUM({L(C_DCOST[m])}{r}:{L(C_DCOST[m])}{last})' for m in SEL)
        ws.cell(r, C_TOT, f'=IF(${L(C_FLV)}{r}="No fit","",IFERROR(CHOOSE(MATCH(BillingMode,{CHOOSE_ARR},0),{parts}),""))')
        band = fill(BAND) if idx % 2 else None
        for rr in range(r, last + 1):
            for j in range(1, len(VM_COLS) + 1):
                c = ws.cell(rr, j); c.font, c.border = BODY, BOX
                c.alignment = CENTER if j in (1, 4, 6, 7, 8, 9, 10, 11, C_FLV, C_FLV + 1, C_FLV + 2, C_DISK) else LEFT
                if band: c.fill = band
                if j in (9, 11, C_DSIZE) or j in C_COMP.values() or j in C_DCOST.values() or j == C_TOT: c.number_format = MONEY
            ws.cell(rr, C_TOT).font = BOLD; ws.cell(rr, C_TOT).fill = TOTAL_FILL
        ws.cell(r, C_NOTE).alignment = Alignment(wrap_text=True, vertical='center')
        if obs and n == 1 and len(obs) > 110: ws.row_dimensions[r].height = 13 * min(4, len(obs) // 110 + 1)
        if v['flag'] == 'EOL': ws.cell(r, 7).font = font(bold=True, color=RED)
        fc = ws.cell(r, C_FLV); fc.font = font(bold=True, color='0000FF')
        if fl != 'No fit' and cat[fl]['series'] != BASE or (v['vcpu'], v['ram']) in MAP: fc.fill = MAPPED_FILL
        if fl == 'No fit': fc.font = font(bold=True, color=RED)
        if obs and obs.startswith('ATTENTION'): ws.cell(r, C_NOTE).font = font(color=RED)
        if n > 1:
            for j in MERGED:
                ws.merge_cells(start_row=r, start_column=j, end_row=last, end_column=j)
        r = last + 1
    ws.freeze_panes = ws.cell(HDR + 1, 3)
    ws.auto_filter.ref = f'A{HDR}:{L(len(VM_COLS))}{max(r - 1, HDR)}'
    ws.column_dimensions['C'].hidden = True; ws.column_dimensions[L(C_HELP)].hidden = True
    ws.sheet_view.zoomScale = 90
    for n_, txt in COMMENTS.items():
        if n_ in COL: ws.cell(HDR, COL[n_]).comment = Comment(txt, 'Quotation', width=320, height=140)
    ws.sheet_properties.tabColor = '808080' if name == 'VMs_OFF' else RED
    if name == 'VMs_OFF':
        ws.cell(HDR, 1).comment = Comment('Powered-off VMs. Counted in the Summary totals only when IncludeOff = "Yes" '
                                          '(customer decision).', 'Quotation')
    return ws


write_vm_sheet('VMs_ON', ON)
write_vm_sheet('VMs_OFF', OFF)
wb.move_sheet('Price_List', offset=2)     # Summary, VMs_ON, VMs_OFF, Price_List

# ------------------------------------------------------------------ Summary
ws = summary
ws.sheet_view.showGridLines = False
ws.sheet_properties.tabColor = DARK
widths = [34, 17, 17, 17, 17, 17, 17, 17]
for j, w in enumerate(widths, start=1): ws.column_dimensions[L(j)].width = w
ws.merge_cells('A1:H1'); ws.merge_cells('A2:H2')
ws['A1'] = f'{CUSTOMER}' + (f' - {PROJECT}' if PROJECT else '') + ' - VMware to Huawei Cloud (IaaS) quotation'
ws['A1'].font, ws['A1'].fill, ws['A1'].alignment = font(18, True, 'FFFFFF'), fill(RED), Alignment(vertical='center', indent=1)
for j in range(1, 9): ws.cell(1, j).fill = fill(RED)
ws.row_dimensions[1].height = 36
ws['A2'] = (f'Huawei Cloud {REGION_NAME} - base family {BASE} ({BASE_TYPE}) - list prices in USD, retrieved {meta["retrieved"]} - '
            f'prepared {datetime.date.today().isoformat()}. Like-for-like IaaS sizing; modernization is out of scope for this phase.')
ws['A2'].font, ws['A2'].alignment = font(9, italic=True, color=GREY), Alignment(vertical='center', indent=1)

colref = lambda sheet, c_: f'{sheet}!${c_}:${c_}'
cnt = lambda sheet: f'COUNTIF({colref(sheet, L(COL["# Disks"]))},">=0")'
WIN = lambda sheet: f'SUMIFS({colref(sheet, "H")},{colref(sheet, "F")},"Windows")'
LIC_PRICE = f'INDEX(Price_List!$E:$E,MATCH("{WIN_LIC}",Price_List!$A:$A,0))'
LIC = lambda sheet: f'IFERROR(ROUNDUP({WIN(sheet)}/8,0)*{LIC_PRICE},0)'
INC = 'IncludeOff'
in_scope = lambda expr_on, expr_off: f'{expr_on}+IF({INC}="Yes",{expr_off},0)'

# KPI cards (row 4-6)
COMP_TOTAL_ROW = {}   # filled after the comparison table is placed
kpis = [('POWERED-ON VMS', f'={cnt("VMs_ON")}', '#,##0', f'+ {len(OFF)} powered off (VMs_OFF)'),
        ('VCPU', f'=SUM(VMs_ON!$H:$H)', '#,##0', 'powered-on'),
        ('RAM (GIB)', f'=SUM(VMs_ON!$I:$I)', '#,##0', 'powered-on'),
        ('DISK (TIB)', f'=SUM(VMs_ON!${L(COL["Total Disk (GiB)"])}:${L(COL["Total Disk (GiB)"])})/1024', '#,##0.0', 'allocated, powered-on'),
        ('TOTAL PER MONTH (USD)', None, MONEY0, 'in scope, mode = BillingMode')]
for j, (lab, val, nf, sub) in enumerate(kpis):
    col = 1 + j
    c1 = ws.cell(4, col, lab); c1.font = font(8, True, GREY)
    c2 = ws.cell(5, col, val); c2.font = font(18, True, RED if j == 4 else DARK); c2.number_format = nf
    c3 = ws.cell(6, col, sub); c3.font = font(8, italic=True, color=GREY)
    for rr in (4, 5, 6):
        c = ws.cell(rr, col); c.fill = fill(LIGHT); c.alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(4, col).border = Border(top=Side(style='thick', color=RED))
ws.row_dimensions[5].height = 30
KPI_TOTAL = ws.cell(5, 5)

# Inputs
section(ws, 8, 'Inputs (change these)')
inputs = [('Default disk type', A.disk_type, list(DISKS), 'DiskType', 'Disk type applied to every disk line (VMs_ON / VMs_OFF).'),
          ('Billing mode for totals', MODES[TOTAL_MODE]['label'], MODE_LABELS, 'BillingMode',
           'Drives the Total column of the VM sheets and the TOTAL PER MONTH card.'),
          ('Include powered-off VMs', A.include_off, ['No', 'Yes'], 'IncludeOff',
           'Customer decision: "Yes" adds the powered-off VMs (VMs_OFF) to every "in scope" figure.')]
for i, (lab, val, opts, nm_, note) in enumerate(inputs, start=9):
    ws.cell(i, 1, lab).font = BOLD
    c = ws.cell(i, 2, val); c.fill, c.font, c.border = INPUT_FILL, BLUE, BOX
    ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
    ws.cell(i, 4, note).font = NOTE
    c.comment = Comment(note, 'Quotation')
    dv = DataValidation(type='list', formula1='"' + ','.join(opts) + '"', allow_blank=False)
    ws.add_data_validation(dv); dv.add(c)
    wb.defined_names[nm_] = DefinedName(nm_, attr_text=f'Summary!$B${i}')

# Assumptions
section(ws, 13, 'Assumptions')
excl_txt = '; '.join(f'{n} {k}' for k, n in excluded.items())
mapped_specs = sorted({(v['vcpu'], v['ram']) for v in vms if (v['vcpu'], v['ram']) in MAP})
assume = [('Source', ', '.join(os.path.basename(p) for p, _ in sources) + ' (tabs vInfo, vCPU, vMemory, vDisk)'),
          ('Target region', f'Huawei Cloud {REGION_NAME} ({REGION})'),
          ('Base flavor family', f'{BASE} ({BASE_TYPE}): cheapest flavor with vCPU and RAM >= the VM, ranked by {MODES[RANK[0]]["label"]}'),
          ('VMs outside the base family', (f'{sum(1 for v in vms if (v["vcpu"], v["ram"]) in MAP)} VMs / {len(mapped_specs)} specs mapped per the accepted plan'
                                           + (f' "{A.plan_label}"' if A.plan_label else '') + ' (see table below)') if MAP else 'None'),
          ('Sizing', 'Current vCPU / RAM per VM (no right-sizing); disk = allocated vDisk capacity'),
          ('Scope', f'{len(ON)} powered-on VMs (VMs_ON); {len(OFF)} powered-off VMs (VMs_OFF), counted only if IncludeOff = Yes.'
                    + (f' Excluded: {excl_txt}.' if excl_txt else '')),
          ('Billing modes quoted', ', '.join(MODE_LABELS) + '. All figures per month; RI = No Upfront.'),
          ('Disks', 'Capacity price only. With RI compute, disks are billed pay-per-use (RI cannot be combined with yearly disks).'),
          ('Currency', 'USD, Huawei Cloud list prices (Price_List), no discounts')]
for i, (k, v) in enumerate(assume, start=14):
    ws.cell(i, 1, k).font = BOLD
    ws.cell(i, 2, v).font = BODY
    ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=8)
r = 14 + len(assume) + 1

# Cost comparison (in scope) + chart
section(ws, r, 'Cost comparison by billing mode - total in scope (USD)')
header(ws, r + 1, 1, ['Billing mode', 'Compute / month', 'Disk / month', 'Windows license / month', 'Total / month',
                      'Total / 12 months', 'Commitment (months)', 'Commitment total'], height=32)
r += 2; cmp_first = r
for m in SEL:
    cc, dc = L(C_COMP[m]), L(C_DCOST[m]); term = MODES[m]['term']
    ws.cell(r, 1, MODES[m]['label'])
    ws.cell(r, 2, '=' + in_scope(f'SUM(VMs_ON!${cc}:${cc})', f'SUM(VMs_OFF!${cc}:${cc})'))
    ws.cell(r, 3, '=' + in_scope(f'SUM(VMs_ON!${dc}:${dc})', f'SUM(VMs_OFF!${dc}:${dc})'))
    ws.cell(r, 4, '=' + in_scope(LIC('VMs_ON'), LIC('VMs_OFF')))
    ws.cell(r, 5, f'=B{r}+C{r}+D{r}')
    ws.cell(r, 6, f'=E{r}*12')
    ws.cell(r, 7, term if term else 'none')
    ws.cell(r, 8, f'=E{r}*G{r}' if term else '-')
    for j in range(1, 9):
        c = ws.cell(r, j); c.border, c.font = BOX, BOLD if j in (1, 5) else BODY
        c.number_format = MONEY0 if j in (2, 3, 4, 5, 6, 8) else 'General'
        c.alignment = CENTER if j == 7 else (LEFT if j == 1 else Alignment(horizontal='right'))
    ws.cell(r, 5).fill = TOTAL_FILL
    r += 1
cmp_last = r - 1
KPI_TOTAL.value = f'=IFERROR(INDEX($E${cmp_first}:$E${cmp_last},MATCH(BillingMode,$A${cmp_first}:$A${cmp_last},0)),0)'
ws.cell(r, 1, 'Commitment total = Total / month x contract months. Pay-per-use has no commitment. '
              'Windows license priced per month on a 1-year term in every mode.').font = NOTE
if nm > 1:
    ch = BarChart(); ch.type = 'bar'; ch.style = 10
    ch.title = 'Total per month (USD), in scope'; ch.y_axis.title = None; ch.x_axis.title = None
    ch.add_data(Reference(ws, min_col=5, min_row=cmp_first - 1, max_row=cmp_last), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=cmp_first, max_row=cmp_last))
    ch.legend = None; ch.height = 3 + 1.2 * nm; ch.width = 13
    ch.series[0].graphicalProperties.solidFill = RED; ch.series[0].graphicalProperties.line.solidFill = RED
    ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True
    ch.dataLabels.showSerName = ch.dataLabels.showCatName = ch.dataLabels.showLegendKey = False
    ch.dataLabels.numFmt = '$#,##0'; ch.y_axis.numFmt = '#,##0'
    ch.y_axis.majorGridlines = None; ch.x_axis.scaling.orientation = 'maxMin'
    ch.y_axis.delete = True; ch.x_axis.delete = False
    ws.add_chart(ch, f'J{cmp_first - 2}')
r += 3


def style_rows(r1, r2, ncols, total_rows, off_row):
    for rr in range(r1, r2 + 1):
        for j in range(1, ncols + 1):
            c = ws.cell(rr, j); c.border = BOX
            c.font = BOLD if rr in total_rows else BODY
            if rr in total_rows: c.fill = TOTAL_FILL
            if rr == off_row: c.fill, c.font = OFF_FILL, font(italic=True, color=GREY)


def block(r, title, cols, site_parts, off_parts, money):
    """Rows: one per site (powered-on) - Powered-on total - Powered-off VMs (VMs_OFF) - Total in scope."""
    ws.cell(r, 1, title).font = font(11, True, DARK)
    header(ws, r + 1, 1, ['Site'] + cols, height=30)
    r += 2; first = r; n = len(cols)
    for site in SITES:
        ws.cell(r, 1, site)
        for j, f_ in enumerate(site_parts, start=2): ws.cell(r, j, f_(site, r))
        r += 1
    on_tot = r; ws.cell(r, 1, 'Powered-on total')
    for j in range(2, n + 2): ws.cell(r, j, f'=SUM({L(j)}{first}:{L(j)}{r - 1})')
    off = r + 1; ws.cell(off, 1, 'Powered-off VMs (VMs_OFF)')
    for j, f_ in enumerate(off_parts, start=2): ws.cell(off, j, f_(off))
    tot = r + 2; ws.cell(tot, 1, 'Total in scope (IncludeOff)')
    for j in range(2, n + 2): ws.cell(tot, j, f'={L(j)}{on_tot}+IF({INC}="Yes",{L(j)}{off},0)')
    style_rows(first, tot, n + 1, [on_tot, tot], off)
    for j in range(1, n + 2): ws.cell(tot, j).border = TOP2
    for rr in range(first, tot + 1):
        for j in range(2, n + 2): ws.cell(rr, j).number_format = money
    return tot + 3


section(ws, r, 'Inventory by site'); r += 2
S_ON = lambda c_: (lambda site, r: f'=SUMIFS({colref("VMs_ON", c_)},{colref("VMs_ON", "A")},"{site}")')
TD, ND = L(COL['Total Disk (GiB)']), L(COL['# Disks'])
r = block(r - 1, '', ['VMs', 'vCPU', 'RAM (GiB)', 'Disk (TiB)', '# Disks'],
          [lambda site, r: f'=COUNTIFS({colref("VMs_ON", "A")},"{site}")', S_ON('H'), S_ON('I'),
           lambda site, r: f'=SUMIFS({colref("VMs_ON", TD)},{colref("VMs_ON", "A")},"{site}")/1024', S_ON(ND)],
          [lambda r: f'={cnt("VMs_OFF")}', lambda r: '=SUM(VMs_OFF!$H:$H)', lambda r: '=SUM(VMs_OFF!$I:$I)',
           lambda r: f'=SUM(VMs_OFF!${TD}:${TD})/1024', lambda r: f'=SUM(VMs_OFF!${ND}:${ND})'], '#,##0')

section(ws, r, 'Costs by billing mode and site (USD per month)'); r += 2
HL = L(C_HELP)
on_site = lambda c_: (lambda site, r: f'=SUMIFS({colref("VMs_ON", c_)},{colref("VMs_ON", HL)},"{site}")')
lic_site = (lambda site, r: f'=IFERROR({LIC("VMs_ON")}*SUMIFS({colref("VMs_ON", "H")},{colref("VMs_ON", "A")},"{site}",'
                            f'{colref("VMs_ON", "F")},"Windows")/{WIN("VMs_ON")},0)')
tot_bcd = lambda *a: f'=B{a[-1]}+C{a[-1]}+D{a[-1]}'
for m in SEL:
    cc, dc = L(C_COMP[m]), L(C_DCOST[m])
    dl = 'Disk (pay-per-use)' if m.startswith('ri') else 'Disk'
    r = block(r, MODES[m]['label'], ['Compute', dl, 'Windows license', 'Total'],
              [on_site(cc), on_site(dc), lic_site, tot_bcd],
              [lambda rr, cc=cc: f'=SUM(VMs_OFF!${cc}:${cc})', lambda rr, dc=dc: f'=SUM(VMs_OFF!${dc}:${dc})',
               lambda rr: f'={LIC("VMs_OFF")}', tot_bcd], MONEY0)
ws.cell(r - 2, 1, 'Windows packs are counted separately for powered-on and powered-off VMs and split between sites by Windows cores.').font = NOTE

if MAP:
    section(ws, r, 'VMs outside the base family (accepted plan' + (f': {A.plan_label})' if A.plan_label else ')'))
    header(ws, r + 1, 1, ['VM spec (vCPU / GiB)', 'VMs on', 'VMs off', 'Flavor', 'Family', 'Flavor size', 'Oversize', f'{BASE} option'], height=30)
    r += 2
    for s in mapped_specs:
        k = MAP[s]; e = cat[k]; bp = BASE_PICK[s]; o = oversize(e, *s)
        vals = [f'{fmt(s[0])} / {fmt(s[1])}', sum(1 for v in ON if (v['vcpu'], v['ram']) == s), sum(1 for v in OFF if (v['vcpu'], v['ram']) == s),
                k, e['series'], f'{e["vcpu"]} / {fmt(e["ram"])}', f'{o:.1f}x', bp or 'none fits']
        for j, val in enumerate(vals, start=1):
            c = ws.cell(r, j, val); c.border, c.font, c.alignment = BOX, BODY, CENTER if j > 1 else LEFT
        if o >= 2: ws.cell(r, 7).font = font(bold=True, color=RED)
        r += 1
    r += 2

section(ws, r, 'VMs by OS family')
header(ws, r + 1, 1, ['OS Family', 'OS Flag'] + [f'{s} (on)' for s in SITES] + ['Powered-on total', 'Powered-off'], height=30)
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
style_rows(ostart, r, 4 + nS, [r], None)
for rr in range(ostart, r + 1):
    ws.cell(rr, 2).alignment = CENTER
    if ws.cell(rr, 2).value == 'EOL': ws.cell(rr, 2).font = font(bold=True, color=RED)

r += 3
section(ws, r, 'How to read this workbook')
for i, t in enumerate([
        'Yellow cells are inputs (named DiskType, BillingMode, IncludeOff); everything else recalculates from them and from Price_List.',
        'VMs_ON / VMs_OFF: one line per disk; VM-level columns are merged across the disk lines. VMs_OFF counts only when IncludeOff = Yes.',
        f'Target Flavor = cheapest {BASE} with vCPU and RAM >= the VM. Red fill = outside the base family (accepted plan, explained in Notes).',
        'Notes in red start with ATTENTION: the flavor is 2x or more the VM in vCPU or RAM; review with the customer.',
        'Prices are INDEX/MATCH lookups on Price_List: editing a flavor or a price reprices everything. 1-year / 3-year RI = No Upfront.',
        'Disks: capacity price only (no IOPS/throughput data in RVTools), allocated size. With RI, disks are billed pay-per-use.',
        'Windows license: Datacenter 8-core packs = Windows cores / 8, rounded up; not in the VM Total column.',
        'OS Flag: EOL = end of life - Licensed = OS license cost (Windows, RHEL, SUSE) - OK = free distro. '
        'Environment is inferred from network names; "Unclassified" needs customer confirmation.'], start=1):
    c = ws.cell(r + i, 1, f'{i}. {t}'); c.font = BODY
    ws.merge_cells(start_row=r + i, start_column=1, end_row=r + i, end_column=8)
ws.freeze_panes = 'A3'
for s_ in wb.worksheets:
    s_.page_setup.orientation = 'landscape'; s_.page_setup.fitToWidth = 1; s_.page_setup.fitToHeight = 0
    s_.sheet_properties.pageSetUpPr.fitToPage = True

# hidden config: the answers this workbook was built with (read by verify_quote.py)
cfg = dict(customer=CUSTOMER, project=PROJECT, region=REGION, family=BASE, modes=SEL, rank_mode=RANK[0], disk_type=A.disk_type,
           maps={spec_key(*s): k for s, k in MAP.items()}, plan_label=A.plan_label, include_off=A.include_off,
           total_mode=TOTAL_MODE, allow_unpriced=A.allow_unpriced,
           columns=dict(flavor=C_FLV, comp={m: C_COMP[m] for m in SEL}, disk=C_DISK, dsize=C_DSIZE, dtype=C_DTYPE,
                        dcost={m: C_DCOST[m] for m in SEL}, total=C_TOT, note=C_NOTE, helper=C_HELP, header_row=HDR))
cf = wb.create_sheet('_config'); cf['A1'] = json.dumps(cfg); cf.sheet_state = 'hidden'

wb.calculation.fullCalcOnLoad = True
tmp = os.path.join(tempfile.mkdtemp(), os.path.basename(OUT))
wb.save(tmp)
try:
    shutil.copyfile(tmp, OUT)
except PermissionError:
    raise SystemExit(f'Cannot write {OUT}: it is probably open in Excel. Close it and run again (built copy: {tmp}).')

# ------------------------------------------------------------------ facts for the ADR
def tot(rows):
    return dict(vms=len(rows), vcpu=sum(v['vcpu'] for v in rows), ram_gib=round(sum(v['ram'] for v in rows)),
                disk_tib=round(sum(s for v in rows for _, s in v['disks']) / 1024, 1), disks=sum(len(v['disks']) for v in rows))
att = [dict(vm=v['vm'], state=v['state'], vcpu=v['vcpu'], ram=v['ram'], flavor=pick(v), oversize=round(oversize(cat[pick(v)], v['vcpu'], v['ram']), 1))
       for v in vms if pick(v) != 'No fit' and oversize(cat[pick(v)], v['vcpu'], v['ram']) >= 2]
facts = dict(customer=CUSTOMER, project=PROJECT, workbook=OUT, sources=[p for p, _ in sources], sites=SITES, excluded=dict(excluded),
             region=REGION, region_name=REGION_NAME, family=BASE, family_type=BASE_TYPE, family_max=BASE_MAX,
             modes=[MODES[m]['label'] for m in SEL], rank_mode=MODES[RANK[0]]['label'], disk_type=A.disk_type,
             plan_label=A.plan_label, mapped=[dict(spec=spec_key(*s), flavor=MAP[s], family=cat[MAP[s]]['series'],
                                                    vms=sum(1 for v in vms if (v['vcpu'], v['ram']) == s)) for s in mapped_specs],
             attention=att, unpriced_vms=sum(1 for v in vms if pick(v) == 'No fit'),
             on=tot(ON), off=tot(OFF), on_by_site={s: tot([v for v in ON if v['site'] == s]) for s in SITES},
             os_on=C.Counter(v['os'] for v in ON).most_common(), os_off=C.Counter(v['os'] for v in OFF).most_common(),
             fam_flag_on=[[f'{a} | {b}', n] for (a, b), n in C.Counter((v['fam'], v['flag']) for v in ON).most_common()],
             env_on=C.Counter(v['env'] for v in ON).most_common(), tools_os_missing=sum(1 for v in vms if not v['tools_os']),
             windows_cores_on=sum(v['vcpu'] for v in ON if v['fam'] == 'Windows'),
             windows_cores_off=sum(v['vcpu'] for v in OFF if v['fam'] == 'Windows'),
             prices=meta, fx_rate=FX, win_license_brl=A.win_license_brl, include_off=A.include_off)
json.dump(facts, open(os.path.join(OUT_DIR, 'quote_facts.json'), 'w'), indent=1, default=str)
print(json.dumps({k: facts[k] for k in ('on', 'off', 'excluded', 'sites', 'family', 'modes', 'disk_type', 'unpriced_vms')}, default=str))
print(f'mapped specs: {len(mapped_specs)}, ATTENTION VMs: {len(att)}')
print('wrote', OUT)
