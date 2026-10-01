# VMware → Huawei Cloud migration quotation skill

A [Claude Code](https://docs.claude.com/en/docs/claude-code) / Claude **agent skill** that turns a customer's
**RVTools** export (VMware inventory) into a **Huawei Cloud IaaS migration quotation**:

- an **Excel workbook** priced from the public Huawei Cloud price calculator, and
- an **ADR** (Architecture Decision Record) explaining how the quote was built.

It packages a process refined on real pre-sales quotes, so every new customer gets the same verified result in
minutes instead of days.

---

## What it does

1. **Reads the RVTools file(s)**: tabs `vCPU`, `vMemory` and `vDisk`, joined on `VM UUID`, plus `vInfo` for site
   and network names. Several files (one per vCenter or site) can go into one quote.
2. **Fetches today's Huawei list prices** (USD) for the region, LA-São Paulo1 by default: ECS flavors, EVS disks
   and the USD→BRL exchange rate. It uses the same data the calculator page loads.
3. **Sizes every VM like-for-like**: same vCPU, RAM and disk.
   - **Compute:** the **cheapest X1 flavor** with at least the VM's vCPU and RAM.
   - **VMs above X1's limits** (16 vCPU / 128 GiB): listed once per distinct spec in `No_X1_Fit_Specs.xlsx`,
     pre-filled with the **cheapest C7n/M7n that fits**. You can edit the choice and rebuild.
   - **Observations:** every mapped VM gets a note explaining the mapping. Notes are flagged **ATTENTION** when
     the flavor is 2x or more what the VM has.
   - **Disks:** allocated capacity on **General Purpose SSD V2**, capacity price only. SSD and High I/O are
     available too.
4. **Prices three billing modes**:
   - **Pay-per-use × 730 h:** USD per month.
   - **Monthly package:** USD per month.
   - **1-year RI (No Upfront):** per month and as a 12-month total. With RI, disks are priced pay-per-use,
     because RI can't be combined with yearly disks.
5. **Windows license**: Windows Server Datacenter 8-core packs (total Windows cores ÷ 8, rounded up), at a price
   you provide in BRL, converted to USD.
6. **Powered-off VMs** are priced on their **own sheet**. A **Yes/No switch** decides whether they count in the
   totals, because that's a customer decision.
7. **Excludes** templates and vCLS agent VMs. vCLS VMs belong to vSphere itself and aren't workloads.
8. **Verifies** the workbook independently against the RVTools data and the price snapshot: every VM, disk line,
   flavor, price and formula. It also prints the totals Excel will show.
9. **Writes the ADR** from a template.

## What you get

| File | Content |
|---|---|
| `<Customer>_VMware_Quotation.xlsx` | **Summary:** assumptions with three controls (default disk type, billing-mode drop-down, include-powered-off switch), totals by site, one cost table per billing mode (compute · disk · Windows license · total; powered-on / powered-off / total in scope), VMs by OS family. **VMs_ON / VMs_OFF:** one line per disk, with VM, environment, OS (EOL / licensed flags), vCPU, RAM, target flavor, prices, a total per VM and notes. **Price_List:** Huawei list prices; every price in the VM sheets is a formula on this tab. |
| `No_X1_Fit_Specs.xlsx` | Distinct vCPU/RAM specs above X1 limits, with the flavor used (editable) |
| `quote_facts.json` | Numbers used to write the ADR |
| `ADR-001-cloud-migration-quotation-strategy.md` | Context, decisions, indicative totals, risks, out of scope |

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

You can also call it by name with `/rvtools-huawei-quotation`. Claude asks only the customer-specific questions
(powered-off VMs, Windows license price, site names), builds the files, verifies them, flags the oversized VMs and
writes the ADR.

### Running the scripts directly
```bash
SK=skills/rvtools-huawei-quotation/scripts
eval "$(bash $SK/ensure_openpyxl.sh)"
python3 $SK/fetch_prices.py out/prices                       # --region sa-brazil-1 (default)
python3 $SK/build_quote.py --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2" \
    --customer "Acme" --out-dir out --prices-dir out/prices \
    --win-license-brl <BRL per 8-core pack per month> --include-off No
python3 $SK/verify_quote.py --workbook out/Acme_VMware_Quotation.xlsx \
    --rvtools "dc1.xlsx::DC1" --rvtools "dc2.xlsx::DC2" --prices-dir out/prices
```
To change the flavor of VMs above X1's limits, edit column E of `out/No_X1_Fit_Specs.xlsx` (a code such as
`c7n.6xlarge.2`, or `m7n 32 vCPU 256 GB`) and run `build_quote.py` again. Your edits are kept, and a blank cell
leaves that spec unpriced on purpose.

## How it's organized
```
skills/rvtools-huawei-quotation/
├── SKILL.md                  # workflow Claude follows
├── references/decisions.md   # why each rule exists (read by Claude when data doesn't fit a rule)
├── assets/adr_template.md    # ADR skeleton
└── scripts/
    ├── rvtools_common.py     # RVTools reader (stdlib only), OS/EOL/environment tagging, price parsing
    ├── fetch_prices.py       # Huawei calculator price + exchange-rate snapshot
    ├── build_quote.py        # builds the workbook, mapping file and quote_facts.json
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
- **Windows license model:** packs counted on total cores. Microsoft usually requires at least 8 cores per VM,
  which can raise the count. Confirm the price source.
- **Out of scope:** network, security, backup, DR and migration services.
- **Environment tags** (PRD/HLG/DEV/DMZ) are inferred from network names and may be "Unclassified".
- **Not affiliated with Huawei.** The price endpoints are the public calculator's and can change without notice.
  If `fetch_prices.py` fails, the skill stops rather than guessing prices.
