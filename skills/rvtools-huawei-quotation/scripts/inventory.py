"""First look at one or more RVTools exports, before any question is asked. Standard library only.

Usage: python inventory.py --rvtools FILE[::SITE] [--rvtools FILE2[::SITE2]] [--json out.json]

Prints sites, powered-on / powered-off VMs, excluded VMs, OS mix (Windows share, EOL), Windows cores, the largest
VMs and the distinct vCPU/RAM specs. These facts drive the questions asked in SKILL.md step 2.
"""
import argparse, json, collections as C
from rvtools_common import load_inventory

ap = argparse.ArgumentParser()
ap.add_argument('--rvtools', action='append', required=True, help='RVTools xlsx, optionally FILE::SITE_LABEL')
ap.add_argument('--json', help='also write the facts to this file')
A = ap.parse_args()

sources = [(s.split('::')[0], s.split('::')[1] if '::' in s else None) for s in A.rvtools]
vms, excluded = load_inventory(sources)


def tot(rows):
    return dict(vms=len(rows), vcpu=sum(v['vcpu'] for v in rows), ram_gib=round(sum(v['ram'] for v in rows)),
                disk_tib=round(sum(s for v in rows for _, s in v['disks']) / 1024, 1))


ON = [v for v in vms if v['state'] == 'ON']
OFF = [v for v in vms if v['state'] == 'OFF']
facts = dict(
    sites=sorted({v['site'] for v in vms}),
    on=tot(ON), off=tot(OFF), excluded=dict(excluded),
    on_by_site={s: tot([v for v in ON if v['site'] == s]) for s in sorted({v['site'] for v in ON})},
    windows_vms_on=sum(1 for v in ON if v['fam'] == 'Windows'), windows_cores_on=sum(v['vcpu'] for v in ON if v['fam'] == 'Windows'),
    windows_vms_off=sum(1 for v in OFF if v['fam'] == 'Windows'),
    windows_cores_min8_on=sum(max(8, v['vcpu']) for v in ON if v['fam'] == 'Windows'),
    os_families=C.Counter(v['fam'] for v in vms).most_common(),
    eol=C.Counter(v['os'] for v in vms if v['flag'] == 'EOL').most_common(),
    environments_on=C.Counter(v['env'] for v in ON).most_common(),
    max_vcpu=max((v['vcpu'] for v in vms), default=0), max_ram=max((v['ram'] for v in vms), default=0),
    distinct_specs=len({(v['vcpu'], v['ram']) for v in vms}),
    biggest=[dict(vm=v['vm'], site=v['site'], state=v['state'], vcpu=v['vcpu'], ram=v['ram'])
             for v in sorted(vms, key=lambda v: (-v['vcpu'], -v['ram']))[:10]],
    ram_per_vcpu_above_8=sum(1 for v in vms if v['vcpu'] and v['ram'] / v['vcpu'] > 8),
)

print(f"Sites: {', '.join(facts['sites'])}")
print(f"Powered on : {facts['on']['vms']} VMs, {facts['on']['vcpu']} vCPU, {facts['on']['ram_gib']} GiB RAM, {facts['on']['disk_tib']} TiB disk")
print(f"Powered off: {facts['off']['vms']} VMs, {facts['off']['vcpu']} vCPU, {facts['off']['ram_gib']} GiB RAM, {facts['off']['disk_tib']} TiB disk")
print(f"Excluded   : {facts['excluded'] or 'none'}")
print(f"Windows    : {facts['windows_vms_on']} VMs on ({facts['windows_cores_on']} vCPU, {facts['windows_cores_min8_on']} cores to license "
      f"with min 8 per VM), {facts['windows_vms_off']} off - licenses are not priced, only counted")
print(f"OS families: {facts['os_families']}")
print(f"EOL OS     : {facts['eol'] or 'none'}")
print(f"Environment: {facts['environments_on']}")
print(f"Largest VM : {facts['max_vcpu']} vCPU / {facts['max_ram']:g} GiB RAM; {facts['distinct_specs']} distinct vCPU/RAM specs; "
      f"{facts['ram_per_vcpu_above_8']} VMs with more than 8 GiB per vCPU")
for b in facts['biggest']:
    print(f"   {b['vcpu']:>3} vCPU {b['ram']:>7g} GiB  {b['state']:3} {b['site']:10} {b['vm']}")
if A.json:
    json.dump(facts, open(A.json, 'w'), indent=1, default=str)
