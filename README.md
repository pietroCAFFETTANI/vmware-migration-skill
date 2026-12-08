# VMware → Huawei Cloud migration quotation skill

A [Claude Code](https://docs.claude.com/en/docs/claude-code) / Claude **agent skill** that turns a customer's
**RVTools** export (VMware inventory) into a **Huawei Cloud IaaS migration quotation**:

- an **Excel workbook** priced from the public Huawei Cloud price calculator, and
- an **ADR** (Architecture Decision Record) explaining how the quote was built.

It packages a process refined on real pre-sales quotes, so every new customer gets the same verified result in
minutes instead of days.

---

## What it does

1. **Asks first.** Customer and project name, region, billing modes (multiple choice), instance type
   (General Computing, General Computing-plus, General computing-basic, Memory-optimized…), base flavor family
   (X1, S7n, C7n, aC8…), disk type and powered-off VMs. Each family option comes with numbers
   from the inventory: how many VMs fit, how many would be oversized 2x or more, and the monthly compute cost.
2. **Reads the RVTools file(s)**: tabs `vCPU`, `vMemory` and `vDisk`, joined on `VM UUID`, plus `vInfo` for site
   and network names. Several files (one per vCenter or site) can go into one quote.
3. **Fetches today's Huawei list prices** (USD) for the chosen region: every ECS family in every billing mode
   (pay-per-use, monthly, yearly, 1-year and 3-year RI), EVS disks and the USD→BRL exchange rate. It uses the same
   public data the calculator page loads; no credentials needed.
4. **Sizes every VM like-for-like**: same vCPU, RAM and disk.
   - **Compute:** the cheapest flavor of the **base family** with at least the VM's vCPU and RAM, ranked by the
     first billing mode chosen.
   - **VMs the base family can't hold well** (too big, or only with a flavor 2x+ the VM): Claude **names them in
     the chat and proposes an action plan** to accept: **A** cheapest flavor per spec, **B** fewest families per
     group (balanced / memory-heavy / oversized), **C** like B keeping oversized VMs in the base family, or **X** a
     family you choose per group. Nothing is built until a plan is accepted.
   - **Observations:** every VM outside the base family or 2x+ oversized gets a note; **ATTENTION** when the
     flavor is 2x or more what the VM has.
   - **Disks:** allocated capacity, capacity price only, on the disk type chosen (General Purpose SSD V2 by
     default; only the types sold in the region are offered).
5. **Prices the billing modes chosen**, all per month, plus 12-month and commitment totals. With RI, disks are
   priced pay-per-use, because RI can't be combined with yearly disks.
6. **OS licenses are counted, not priced**: a Summary table lists the Windows Server VMs, their vCPU and the cores
   to license (with the usual minimum of 8 cores per VM), plus RHEL / SUSE VMs, for the customer to consider.
7. **Powered-off VMs** are priced on their **own sheet**; a Yes/No input decides whether they count in the totals.
8. **Excludes** templates and vCLS agent VMs. vCLS VMs belong to vSphere itself and aren't workloads.
9. **Verifies** the workbook independently against the RVTools data and the price snapshot: every VM, disk line,
   flavor, price and formula. It also prints the totals Excel will show.
10. **Writes the ADR** from a template.

## What you get

| File | Content |
|---|---|
| `<Customer>_<Project>_VMware_Quotation.xlsx` | **Summary:** KPI cards, inputs (disk type, billing mode, include powered-off) as named drop-down cells, assumptions, cost comparison by billing mode with chart, inventory by site, one cost table per billing mode (compute · disk · total; powered-on / powered-off / total in scope), VMs outside the base family, OS licenses to be considered, VMs by OS family. **VMs_ON / VMs_OFF:** one line per disk, grouped headers, VM, environment, OS (EOL / licensed flags), vCPU, RAM, target flavor, prices per billing mode, a total per VM and notes. **Price_List:** Huawei list prices; every price in the VM sheets is a formula on this tab. Styled in white with Huawei-red details. |
| `fit_plan.json` | The action plans proposed for VMs outside the base family (the build reads the accepted one) |
| `quote_facts.json` | Numbers used to write the ADR |
| `ADR-001-<Customer>-<Project>-cloud-migration-quotation.md` | Context, decisions, indicative totals, risks, out of scope |

---

## Install

The skill is the folder [`skills/rvtools-huawei-quotation`](skills/rvtools-huawei-quotation).

**Claude Code, just for you:**
```bash
git clone https://github.com/pietroCAFFETTANI/vmware-migration-skill.git
mkdir -p ~/.claude/skills
cp -r vmware-migration-skill/skills/rvtools-huawei-quotation ~/.claude/skills/
```

**Claude Code, for a whole team:** copy the folder into your team repository under
`.claude/skills/rvtools-huawei-quotation/` and commit it. Everyone who opens Claude Code in that repository gets
the skill.

**Claude.ai:** zip the folder (the zip must contain the `rvtools-huawei-quotation/` folder) and upload it under
**Settings → Capabilities → Skills**.
```bash
cd vmware-migration-skill/skills && zip -r rvtools-huawei-quotation.zip rvtools-huawei-quotation
```

**Requirements:** Python 3 with `openpyxl`. The skill can fetch openpyxl itself with
`scripts/ensure_openpyxl.sh` if pip isn't available. It also needs internet access to the Huawei price endpoints
and PyPI.

## Use

In Claude Code, describe the task. The skill triggers on its own:

> Make the Huawei Cloud quotation for this RVTools: `/data/customers/acme/RVTools_export.xlsx`

> We have two RVTools, one per datacenter (`dc1.xlsx`, `dc2.xlsx`). Do the same migration quote, sites DC1 and DC2.

You can also call it by name with `/rvtools-huawei-quotation`. Claude asks the questions above, shows the action
plan for the VMs the base family can't hold, builds the files once you accept it, verifies them and writes the ADR.

### Running the scripts directly
```bash
SK=skills/rvtools-huawei-quotation/scripts
eval "$(bash $SK/ensure_openpyxl.sh)"
python3 $SK/inventory.py --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2"
python3 $SK/fetch_prices.py out/prices --region sa-brazil-1
python3 $SK/options.py --prices-dir out/prices --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2" --modes ri1,payg
python3 $SK/fit_plan.py --prices-dir out/prices --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2" \
    --family X1 --modes ri1,payg --json out/fit_plan.json      # add --group-family balanced=C7n for a custom plan
python3 $SK/build_quote.py --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2" \
    --customer "Acme" --project "DC Exit" --out-dir out --prices-dir out/prices \
    --family X1 --modes ri1,payg --disk-type "General Purpose SSD V2" \
    --plan-json out/fit_plan.json --plan-key A --include-off No
python3 $SK/verify_quote.py --workbook out/Acme_DC_Exit_VMware_Quotation.xlsx \
    --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2" --prices-dir out/prices
```
Billing mode keys: `payg`, `monthly`, `yearly`, `ri1`, `ri3`. `--map "24x48=c7n.6xlarge.2"` overrides one VM spec on
top of the accepted plan.

## How it's organized
```
skills/rvtools-huawei-quotation/
├── SKILL.md                  # workflow Claude follows (questions, plan, build, verify, ADR)
├── references/decisions.md   # why each rule exists (read by Claude when data doesn't fit a rule)
├── assets/adr_template.md    # ADR skeleton
└── scripts/
    ├── rvtools_common.py     # RVTools reader (stdlib only), tagging, regions, disks, billing modes, price parsing
    ├── inventory.py          # first look at the RVTools files
    ├── fetch_prices.py       # Huawei calculator price + exchange-rate snapshot for a region
    ├── options.py            # instance types, families and disks of the region measured against the inventory
    ├── fit_plan.py           # action plans for VMs the base family can't hold
    ├── build_quote.py        # builds the workbook and quote_facts.json
    ├── verify_quote.py       # independent check + expected totals
    └── ensure_openpyxl.sh    # makes openpyxl importable
```

## Limits — read before sending a quote

- **List prices only.** No discounts, no taxes. The prices are a snapshot from the day they were fetched.
- **Like-for-like sizing reproduces on-premises overprovisioning.** No right-sizing from performance data.
- **Disks are quoted at allocated size**, which is an upper bound. RVTools has no disk tier, IOPS or throughput,
  so those aren't quoted.
- **RVTools can't see installed software.** SQL Server, Oracle DB and other licenses must be asked of the
  customer.
- **OS licenses are not priced.** The workbook counts the Windows cores to license (minimum 8 per VM, the usual
  Microsoft rule) and the RHEL / SUSE VMs; the customer or licensing partner prices them.
- **Out of scope:** network, security, backup, DR and migration services.
- **Environment tags** (PRD/HLG/DEV/DMZ) are inferred from network names and may be "Unclassified".
- **Not affiliated with Huawei.** The price endpoints are the public calculator's and can change without notice.
  If `fetch_prices.py` fails, the skill stops rather than guessing prices.
