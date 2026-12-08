"""Shared helpers: read RVTools exports and Huawei calculator price snapshots.

Only the Python standard library is used here, so inventory analysis works even before openpyxl is installed.
"""
import json
import re
import zipfile
import collections as C
import xml.etree.ElementTree as ET

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RID = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'


def read_rvtools(path, want=('vInfo', 'vCPU', 'vMemory', 'vDisk')):
    """Return {tab: [row dict]} for the wanted tabs. Reads the xlsx XML directly (fast, no dependencies)."""
    z = zipfile.ZipFile(path)
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        ss = [''.join(t.text or '' for t in si.iter(NS + 't'))
              for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(NS + 'si')]
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    out = {}
    for s in ET.fromstring(z.read('xl/workbook.xml')).find(NS + 'sheets'):
        if s.get('name') not in want:
            continue
        root = ET.fromstring(z.read('xl/' + rels[s.get(RID)].lstrip('/').replace('xl/', '')))
        rows = []
        for r in root.iter(NS + 'row'):
            row = {}
            for c in r.iter(NS + 'c'):
                v, t = c.find(NS + 'v'), c.get('t')
                col = re.match(r'[A-Z]+', c.get('r')).group()
                if t == 's' and v is not None:
                    val = ss[int(v.text)]
                elif t == 'inlineStr':
                    val = ''.join(x.text or '' for x in c.iter(NS + 't'))
                else:
                    val = v.text if v is not None else None
                row[col] = val
            rows.append(row)
        if not rows:
            out[s.get('name')] = []
            continue
        cols = sorted(rows[0], key=lambda x: (len(x), x))
        hdr = [rows[0][c] for c in cols]
        out[s.get('name')] = [dict(zip(hdr, [r.get(c) for c in cols])) for r in rows[1:]
                              if any(r.get(c) not in (None, '') for c in cols)]
    missing = [t for t in want if t not in out]
    if missing:
        raise SystemExit(f'{path}: missing RVTools tabs {missing} — is this an RVTools export?')
    return out


num = lambda x: float(x) if x not in (None, '') else 0.0


def os_family(o):
    for k, v in [('Windows', 'Windows'), ('Ubuntu', 'Ubuntu'), ('CentOS', 'CentOS'), ('AlmaLinux', 'AlmaLinux'),
                 ('Red Hat', 'Red Hat'), ('Oracle', 'Oracle Linux'), ('Rocky', 'Rocky Linux'), ('Debian', 'Debian'),
                 ('openSUSE', 'openSUSE'), ('SUSE', 'SUSE'), ('Amazon', 'Amazon Linux'), ('Photon', 'Photon OS')]:
        if k in (o or ''):
            return v
    return 'Other/Unknown'


EOL_MARKERS = ('Windows Server 2003', 'Windows Server 2008', 'Windows Server 2012', 'Debian GNU/Linux 9', 'Debian GNU/Linux 10',
               'Red Hat Enterprise Linux 6', 'Red Hat Enterprise Linux 7', '32-bit')


def os_flag(os_name, fam):
    o = os_name or ''
    if fam == 'CentOS' or any(m in o for m in EOL_MARKERS):
        return 'EOL'
    if fam in ('Windows', 'Red Hat', 'SUSE'):
        return 'Licensed'
    return 'OK'


def environment(net, rule):
    """Best-effort environment tag from port-group / anti-affinity rule names (English and Portuguese)."""
    s = ((net or '') + ' ' + (rule or '')).upper()
    if 'DMZ' in s or s.startswith('EXT'): return 'DMZ/EXT'
    if 'PRD' in s or 'PROD' in s: return 'PRD'
    if 'HLG' in s or 'HOMOLOG' in s or 'STG' in s or 'STAGE' in s: return 'HLG/STG'
    if 'DEV' in s or 'DESENV' in s: return 'DEV'
    if 'DEMO' in s: return 'DEMO'
    return 'Unclassified'


def load_inventory(sources):
    """sources: list of (path, site_label or None). Returns (vms, excluded) where each vm has state ON/OFF.

    Excluded (never quoted): templates (Template == 'True') and vCLS agent VMs (vSphere-internal, not migrated).
    The site is the label given on the command line, else the vInfo Datacenter value.
    """
    vms, excluded = [], C.Counter()
    for path, label in sources:
        d = read_rvtools(path)
        mem = {r['VM UUID']: r for r in d['vMemory']}
        info = {r['VM UUID']: r for r in d['vInfo']}
        disks = C.defaultdict(list)
        for r in d['vDisk']:
            disks[r['VM UUID']].append(num(r['Capacity MiB']) / 1024)
        for r in d['vCPU']:
            u = r['VM UUID']
            if r.get('Template') == 'True':
                excluded['templates'] += 1; continue
            if (r['VM'] or '').startswith('vCLS'):
                excluded['vCLS agent VMs'] += 1; continue
            i = info.get(u, {})
            os_ = r.get('OS according to the VMware Tools') or r.get('OS according to the configuration file') or 'Unknown'
            fam = os_family(os_)
            vms.append(dict(site=label or i.get('Datacenter') or 'Site', vm=r['VM'], uuid=u,
                            state='ON' if r['Powerstate'] == 'poweredOn' else 'OFF',
                            env=environment(i.get('Network #1'), i.get('Cluster rule name(s)')),
                            os=os_, fam=fam, flag=os_flag(os_, fam), tools_os=bool(r.get('OS according to the VMware Tools')),
                            vcpu=int(num(r['CPUs'])), ram=round(num(mem[u]['Size MiB']) / 1024, 2) if u in mem else 0.0,
                            disks=[(f'Disk {k}', s) for k, s in enumerate(disks[u], start=1)]))
    return vms, excluded


# ---------------------------------------------------------------- catalogs (Huawei price calculator)
REGIONS = {   # calculator region id -> console name. The calculator also accepts other ids; fetch_prices.py checks them.
    'sa-brazil-1': 'LA-Sao Paulo1', 'la-south-2': 'LA-Santiago', 'la-north-2': 'LA-Mexico City2',
    'na-mexico-1': 'LA-Mexico City1', 'sa-peru-1': 'LA-Lima1', 'sa-argentina-1': 'LA-Buenos Aires1',
    'ap-southeast-1': 'AP-Hong Kong', 'ap-southeast-3': 'AP-Singapore', 'af-south-1': 'AF-Johannesburg',
    'me-east-1': 'ME-Riyadh', 'eu-west-101': 'EU-Dublin', 'tr-west-1': 'TR-Istanbul'}

# EVS disk types: display name -> (calculator code, note). Only "capacity" codes are quoted (see decisions.md §4).
DISK_TYPES = {
    'General Purpose SSD V2': ('GPSSD2.storage', 'Capacity only; provisioned IOPS/throughput billed separately, not quoted (no data).'),
    'General Purpose SSD': ('GPSSD', 'Capacity; IOPS included, scale with size.'),
    'High I/O': ('SAS', 'Capacity; legacy tier, lower performance.'),
    'Ultra-high I/O': ('SSD', 'Capacity; IOPS included, scale with size.'),
    'Extreme SSD': ('ESSD', 'Capacity; IOPS included, scale with size.'),
    'Extreme SSD V2': ('ESSD2.storage', 'Capacity only; provisioned IOPS billed separately, not quoted (no data).'),
}
DEFAULT_DISK = 'General Purpose SSD V2'

# Billing modes. Every mode is shown per month; `term` = commitment in months (0 = none).
# Disk basis: which EVS price the disks use in that mode. RI can't be combined with yearly disks -> pay-per-use disks.
MODES = {
    'payg':    dict(label='Pay-per-use', short='Pay-per-use', term=0, disk='payg'),
    'monthly': dict(label='Monthly package', short='Monthly', term=1, disk='monthly'),
    'yearly':  dict(label='Yearly package', short='Yearly', term=12, disk='yearly'),
    'ri1':     dict(label='1-year RI (No Upfront)', short='RI 1-year', term=12, disk='payg'),
    'ri3':     dict(label='3-year RI (No Upfront)', short='RI 3-year', term=36, disk='payg'),
}
MODE_ORDER = list(MODES)

# Instance types considered when looking for an alternative flavor (x86, general workloads). GPU, disk-intensive,
# ultra-high I/O and Kunpeng (Arm) are left out on purpose: they are never a like-for-like target for a VMware VM.
ALT_TYPES = ('General Computing-plus', 'General Computing', 'Memory-optimized', 'Large Memory')


def parse_catalog(ecs):
    """All x86/Kunpeng ECS flavors of the region, one dict per flavor code:
    series, type, vcpu, ram, payg (USD/h), monthly, yearly, ri1, ri3 (USD/month, No Upfront).
    Linux image = BYOL price for every family (checked on the calculator data); RI records may exist only for BYOL,
    so both images are read and merged per flavor code."""
    out = {}
    for p in ecs['product']['ec2_vm']:
        spec, series, ptype = p.get('spec'), p.get('series'), p.get('performType')
        if not spec or not series or not isinstance(ptype, str) or p.get('imageSpec') not in ('linux', 'byol'):
            continue
        e = out.setdefault(spec, {'series': series, 'type': ptype})
        m = re.match(r'(\d+)', p.get('cpu') or '')
        if m: e['vcpu'] = int(m.group(1))
        m = re.search(r'Memory:(\d+)MB', p.get('productSpecSysDesc') or '')
        if m: e['ram'] = float(m.group(1)) / 1024
        if 'RITime' in p:
            key = {'nodeData.1_3': 'ri1', 'nodeData.3_3': 'ri3'}.get(p['RITime'])
            if key and (p.get('paymentType') or 'nodeData.NO_UPFRONT') == 'nodeData.NO_UPFRONT':
                for pl in p['planList']:
                    if pl.get('originType') == 'perPrice' and pl.get('amount'):
                        e.setdefault(key, pl['amount'])
        else:
            for pl in p['planList']:
                k = {'ONDEMAND': 'payg', 'MONTHLY': 'monthly', 'YEARLY': 'yearly'}.get(pl['billingMode'])
                if k and pl.get('amount'):
                    e.setdefault(k, pl['amount'])
    return {k: v for k, v in out.items() if 'ram' in v and 'vcpu' in v and v.get('payg')}


def monthly_price(e, mode):
    """USD per month of a flavor in a billing mode, or None when the region doesn't sell it that way."""
    if mode == 'payg': return e.get('payg') and e['payg'] * 730
    if mode == 'yearly': return e.get('yearly') and e['yearly'] / 12
    return e.get(mode)


def family(catalog, series):
    s = series.lower()
    return {k: v for k, v in catalog.items() if v['series'].lower() == s}


def rank_mode(modes):
    return modes[0]


def cheapest_fit(flavors, vcpu, ram, modes=('payg',)):
    """Cheapest flavor with vCPU >= and RAM >= the VM that has a price in every selected mode.
    Ranked by the first selected mode (ties: fewer vCPU, less RAM, name)."""
    fits = []
    for k, e in flavors.items():
        if e['vcpu'] >= vcpu and e['ram'] + 1e-6 >= ram and all(monthly_price(e, m) for m in modes):
            fits.append((monthly_price(e, modes[0]), e['vcpu'], e['ram'], k))
    return min(fits)[3] if fits else None


def oversize(e, vcpu, ram):
    """Largest of flavor/VM ratios for vCPU and RAM (1.0 = exact)."""
    return max(e['vcpu'] / vcpu if vcpu else 1.0, e['ram'] / ram if ram else 1.0)


def spec_key(vcpu, ram):
    return f'{vcpu}x{ram:g}'


def parse_maps(items):
    """--map "24x48=c7n.6xlarge.2" -> {(24, 48.0): 'c7n.6xlarge.2'}"""
    out = {}
    for it in items or []:
        try:
            spec, fl = it.split('=', 1)
            v, r = spec.lower().split('x', 1)
            out[(int(v), float(r))] = fl.strip()
        except ValueError:
            raise SystemExit(f'--map {it!r}: expected VCPUxRAM=flavor, e.g. 24x48=c7n.6xlarge.2')
    return out


def load_prices(prices_dir):
    ecs = json.load(open(f'{prices_dir}/ecs_prices.json'))
    evs = json.load(open(f'{prices_dir}/evs_prices.json'))
    meta = json.load(open(f'{prices_dir}/meta.json'))
    meta.setdefault('region_name', REGIONS.get(meta['region'], meta['region']))
    return ecs, evs, meta


def disk_prices(evs):
    """{display name: {'payg': USD/GB-h, 'monthly': USD/GB-month, 'yearly': USD/GB-year}} for disk types sold in the region."""
    raw = {p['resourceSpecCode']: {pl['billingMode']: pl.get('amount') for pl in p['planList']} for p in evs['product']['ebs_volume']}
    out = {}
    for name, (code, _) in DISK_TYPES.items():
        pr = raw.get(code)
        if pr and pr.get('ONDEMAND'):
            out[name] = {'code': code, 'payg': pr.get('ONDEMAND'), 'monthly': pr.get('MONTHLY'), 'yearly': pr.get('YEARLY')}
    return out


def disk_month_price(d, basis):
    """USD per GB-month of a disk type for a disk basis (payg / monthly / yearly)."""
    if basis == 'payg': return d['payg'] * 730
    if basis == 'yearly': return d.get('yearly') and d['yearly'] / 12
    return d.get('monthly')
