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


def parse_flavors(ecs, keep):
    """Linux-image ECS flavors from the calculator productInfo JSON: vcpu, ram, hour, monthly, 1y_month, 1y_hour."""
    out = {}
    for p in ecs['product']['ec2_vm']:
        if p.get('imageSpec') != 'linux' or not p.get('spec') or not keep(p):
            continue
        e = out.setdefault(p['spec'], {'series': p.get('series')})
        e['vcpu'] = int(re.match(r'(\d+)', p['cpu']).group(1))
        if 'productSpecSysDesc' in p:
            e['ram'] = float(re.search(r'Memory:(\d+)MB', p['productSpecSysDesc']).group(1)) / 1024
        if 'RITime' in p:
            if p['RITime'] == 'nodeData.1_3':   # 1-year RI, No Upfront
                for pl in p['planList']:
                    if pl.get('originType') == 'perPrice': e['1y_month'] = pl['amount']
                    if pl.get('originType') == 'perEffectivePrice': e['1y_hour'] = pl['amount']
        else:
            for pl in p['planList']:
                if pl['billingMode'] == 'ONDEMAND': e['hour'] = pl['amount']
                if pl['billingMode'] == 'MONTHLY': e['monthly'] = pl['amount']
    return {k: v for k, v in out.items() if 'ram' in v and 'hour' in v}


def load_prices(prices_dir):
    ecs = json.load(open(f'{prices_dir}/ecs_prices.json'))
    evs = json.load(open(f'{prices_dir}/evs_prices.json'))
    meta = json.load(open(f'{prices_dir}/meta.json'))
    return ecs, evs, meta


def cheapest_fit(flavors, vcpu, ram):
    fits = [(e['hour'], e['vcpu'], e['ram'], k) for k, e in flavors.items() if e['vcpu'] >= vcpu and e['ram'] + 1e-6 >= ram]
    return min(fits)[3] if fits else None
