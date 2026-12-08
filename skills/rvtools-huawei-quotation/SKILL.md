---
name: rvtools-huawei-quotation
description: Turn a customer's RVTools export (VMware inventory .xlsx) into a Huawei Cloud IaaS migration quotation — a styled Excel workbook (Summary dashboard, VMs_ON, VMs_OFF, Price_List) priced from the Huawei price calculator, plus an ADR describing the approach. Asks for region, instance type, base flavor family, disk type and billing modes, and proposes an action plan for VMs the base family can't hold. Use this whenever someone shares RVTools files, a vInfo/vCPU/vMemory/vDisk spreadsheet, or asks to quote, price, size or estimate moving VMware / on-premises VMs to Huawei Cloud (X1, S7n, C7n, M7n, EVS, RI, pay-per-use), even if they only say "do the same process as last time for this new customer" or "make the quotation for this RVTools".
---

# RVTools → Huawei Cloud IaaS quotation

Builds a like-for-like IaaS quote: every VM keeps its vCPU/RAM/disk, is mapped to the cheapest flavor of the base
family the user picks, and is priced in the billing modes the user picks. VMs the base family can't hold well get
an **action plan the user accepts** before anything is built. The deterministic work (reading RVTools, fetching
prices, comparing families, building and checking the workbook) is done by the bundled scripts so every customer
gets the same, verified result. Your job is the judgment around it: ask the questions, explain the trade-offs,
write the ADR, and report honestly.

Everything the user sees in the deliverables (workbook, ADR, plan tables) is in **English**. Talk to the user in
their language.

Read `references/decisions.md` once before starting: it explains *why* each rule exists (powered-off VMs on their
own sheet, RI with pay-per-use disks, OS licenses counted but not priced, disk rules, …), which you need when a new customer's
data doesn't fit a rule.

Scripts live in `scripts/` next to this file (call it `SK`). They need Python 3; `build_quote.py` and
`verify_quote.py` also need openpyxl. Save outputs in the customer's folder (next to the RVTools file), not only in
scratch space: scratch space can be wiped between sessions.

## Workflow

### 0. Customer and project
Before anything else, ask for the **customer name** and the **project name** (AskUserQuestion; offer what the folder
path suggests, e.g. `D:\Customers\<Customer>\<Project>`, as the recommended option, Other to type). They name the
files (`<Customer>_<Project>_VMware_Quotation.xlsx`, `ADR-001-<Customer>-<Project>-…md`) and the workbook title.
Skip it if the user already said them.

### 1. Look at the inventory
```bash
SK=<path to this skill>/scripts
eval "$(bash $SK/ensure_openpyxl.sh)"     # sets PYTHONPATH if openpyxl had to be fetched locally
python3 $SK/inventory.py --rvtools "<file1.xlsx>[::SITE]" [--rvtools "<file2.xlsx>::SITE2"]
```
Tell the user, briefly, what you found: sites, VMs powered on / off, excluded templates and vCLS VMs, OS mix
(Windows share, EOL versions), largest VMs, VMs with a lot of RAM per vCPU.

### 2. Questions, round 1 — region and billing
Ask in one AskUserQuestion call (skip any question the user already answered in their request). OS licenses are
**not** asked or priced: the quote counts them for the customer to consider (decisions.md §6).

| Question | Options (recommended first) |
|---|---|
| **Region** | LA-Sao Paulo1 `sa-brazil-1` (Recommended) · LA-Santiago `la-south-2` · LA-Mexico City2 `la-north-2` · Other (LA-Mexico City1 `na-mexico-1`, LA-Lima1 `sa-peru-1`, LA-Buenos Aires1 `sa-argentina-1`, … see `REGIONS` in `rvtools_common.py`) |
| **Billing modes** (multiSelect) | Pay-per-use · Monthly package · 1-year RI (No Upfront) · 3-year RI (No Upfront). Say in the question that "Yearly package" can be added via Other. |
| **Powered-off VMs** | Keep on VMs_OFF only, out of the totals (Recommended) · Count them in the totals |

If several RVTools files have anonymized or identical Datacenter values, also ask for site labels (`FILE::LABEL`).

Mode keys for the scripts: `payg`, `monthly`, `yearly`, `ri1`, `ri3`. **The first mode in `--modes` ranks the
flavors** (cheapest in that mode): put 1-year RI first when it was chosen, otherwise the first chosen mode.

### 3. Prices and what the region offers
```bash
python3 $SK/fetch_prices.py <customer_dir>/prices_<region> --region <region id>
python3 $SK/options.py --prices-dir <customer_dir>/prices_<region> --rvtools ... --modes <modes>
```
If `fetch_prices.py` fails (network, API change, unknown region id), say so and stop; don't invent prices. The
calculator page itself can't be read with WebFetch (it's a JavaScript app).

`options.py` lists every instance type and family of the region with: largest flavor, vCPU:RAM ratios, which
billing modes have a price (MISSING = a chosen mode isn't sold for it), how many VMs fit, how many would be 2x+
oversized, and the compute cost of the powered-on VMs that fit. Then the disk types sold in the region.

### 4. Questions, round 2 — instance type and disk type
One AskUserQuestion call with two questions:

- **Instance type** (the family category): offer the types that make sense for VM migration — General Computing
  (X1, S7n, S6…), General Computing-plus (C7n, aC8, C9…), General computing-basic (T6, burstable), Memory-optimized
  (M7n, M3…). Recommend the type of the family that fits the most VMs with the fewest 2x+ oversized and the lowest
  cost (usually General Computing / X1). Put the key numbers from `options.py` in each option's description.
- **Disk type**: only the types sold in the region (from `options.py`). Recommend **General Purpose SSD V2**. Always
  apply the disk rules (decisions.md §4): allocated capacity, capacity price only, RI modes use pay-per-use disks.
  Mention that Extreme SSD / Ultra-high I/O are for databases with known IOPS needs.

### 5. Questions, round 3 — base family
Ask which family of the chosen type is the base. Up to 4 options, best first, each with "fits N of M VMs, K would
be 2x+ oversized, ≈ USD X/month compute (first mode)"; list the remaining families of the type in the question
text so the user can type one via Other. Warn when a chosen billing mode is MISSING for a family. Note that
fixed-ratio families (S7n, C7n, M7n) oversize VMs whose vCPU:RAM ratio they lack, while X1 is flexible.

### 6. Action plan for the VMs the base family can't hold
```bash
python3 $SK/fit_plan.py --prices-dir <prices> --rvtools ... --family <FAMILY> --modes <modes> --json <customer_dir>/fit_plan.json
```
It groups the VM specs that need a decision — **ABOVE** (no flavor of the family fits; split balanced /
memory-heavy at 4 GiB per vCPU) and **OVERSIZED** (fits only with a flavor 2x+ the VM) — names the VMs in each spec,
and proposes plans:
- **A — Cheapest flavor per spec** (any general-purpose x86 family; lowest cost, more families to operate)
- **B — Fewest families per group** (usually one family per group; simpler operations, may cost more)
- **C — Like B, but oversized VMs stay in the base family** (only when there are OVERSIZED specs)
- **X — Custom**, when the user wants a given family per group:
  `--group-family balanced=C7n --group-family memory=M7n --group-family oversized=base`

Do **not** write a spreadsheet for this. Tell the user in the chat, in a compact table: each group, its specs and
the VM names (shorten long lists: "vm-a, vm-b, +12 more"), the flavor each plan gives them, oversizing, and each
plan's monthly cost (first mode) and families used. Recommend one plan and say why (e.g. "A saves USD 550/month;
B keeps everything in C6s + X1"). Then ask with AskUserQuestion which plan to apply (A / B / C, Other = custom per
group or a specific flavor for a spec). **Don't build until the user has accepted a plan.** If a custom plan was
asked, re-run `fit_plan.py` with `--group-family`, show plan X, and confirm it.

If `fit_plan.py` says no plan is needed, say so and go on.

### 7. Build
```bash
python3 $SK/build_quote.py --rvtools "<file1.xlsx>[::SITE]" ... --customer "<Customer>" --project "<Project>" --out-dir "<customer_dir>" \
  --prices-dir "<prices>" --family <FAMILY> --modes <modes> --disk-type "<Disk type>" \
  --plan-json "<customer_dir>/fit_plan.json" --plan-key <A|B|C|X> \
  [--map "VCPUxRAM=flavor" ...] --include-off No
```
`--map` overrides single specs on top of the plan (e.g. the user wants one VM spec on a specific flavor). The
build stops if a spec has no fit and no plan entry — that is on purpose; go back to step 6 (`--allow-unpriced`
only if the user explicitly wants those VMs left out of the price).

Outputs in `--out-dir`:
- `<Customer>_<Project>_VMware_Quotation.xlsx` — Summary (KPI cards, inputs, cost comparison + chart, per-mode tables,
  VMs outside the base family, OS mix), VMs_ON, VMs_OFF, Price_List. Layout in references/decisions.md §7.
- `quote_facts.json` — numbers for the ADR.

If the build reports the workbook is open in Excel, ask the user to close it and re-run.

### 8. Verify (always)
```bash
python3 $SK/verify_quote.py --workbook "<out>/<Customer>_<Project>_VMware_Quotation.xlsx" --rvtools ... --prices-dir "<prices>"
```
It prints the answers the workbook was built with (check them against the user's choices), re-reads RVTools and the
price snapshot independently, checks every VM, disk line, flavor choice, price and formula, and prints the totals
Excel will show. A RESULT other than OK means the quote is not ready: fix it first.

### 9. Write the ADR
Fill `assets/adr_template.md` into `<customer_dir>/ADR-001-<Customer>-<Project>-cloud-migration-quotation.md` using
`quote_facts.json`, the accepted plan and the verify output. Replace every `{PLACEHOLDER}`; drop rows that don't
apply. Keep it short and factual; customer-specific risks go in Consequences.

### 10. Report
Tell the user, concisely: files written and where; the choices applied (region, type, family, disk, modes, plan);
VM / vCPU / RAM / disk totals (on and off); excluded VMs and why; VMs outside the base family and ATTENTION cases;
the expected totals per billing mode from verify (computed independently; Excel shows them on open); open items
(OS licenses not priced: say how many Windows VMs and how many cores to license — vCPU and with the 8-cores-per-VM
minimum — plus RHEL/SUSE VMs, from the "OS licenses to be considered" table / verify output; EOL OSes; unclassified
environments; disk tier unknown). Don't claim more than was
checked.

## Adapting
- New requests override these defaults. If a change should become the default for every customer, update the
  scripts and `references/decisions.md` so the skill keeps the knowledge.
- Things RVTools can't tell you — disk tier, IOPS, installed databases (SQL Server, Oracle), real CPU/RAM use —
  must be asked of the customer, not assumed.
