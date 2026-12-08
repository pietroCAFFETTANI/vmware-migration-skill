# Why the quotation works the way it does

These rules came from building the first customer quotes with the pre-sales architect. Each has a reason;
keep the reason in mind when a new customer's data doesn't fit the rule.

## Contents
1. Inputs: which RVTools tabs and why
2. Scope: powered-on, powered-off, excluded VMs
3. Compute sizing and flavor choice
4. Disks
5. Billing modes
6. OS licenses (counted, not priced)
7. Workbook layout (what a reviewer expects to see)
8. Huawei calculator data source
9. Things that went wrong before

## 1. Inputs
- Only **vCPU, vMemory and vDisk** drive the price. vInfo is used just for Datacenter (site), network name
  (environment tag) and anti-affinity rule names.
- Join on **VM UUID**. VM names can be anonymized (`vm-12345`) and are not unique across vCenters.
- Several RVTools files (one per vCenter/site) go into one quote. Give each a site label (`FILE::SP2`) when the
  Datacenter value is anonymized or identical across files.
- RVTools has **no** disk tier (SSD/HDD), IOPS, throughput, installed software (SQL Server, Oracle DB), or
  performance history. vSAN storage policies are not exported either. Don't guess these: say they are unknown.

## 2. Scope
- Powered-on VMs are the base quote (`VMs_ON`).
- Powered-off VMs are priced too, but on their own sheet (`VMs_OFF`). Whether they count is a **customer
  decision** (the first customer excluded them; others may want them), so the Summary has a Yes/No input (IncludeOff)
  instead of a hard-coded choice.
- Never quoted: **templates** (`Template` = True) and **vCLS** VMs (vSphere Cluster Services agents named
  `vCLS-…`, created by vSphere itself, no disks). They are not workloads and do not exist in the cloud.

## 3. Compute sizing
- Like-for-like: current vCPU and RAM, no right-sizing (that is a later modernization phase; the customer
  wants IaaS first).
- The **base family is the user's choice** (asked every time, after `options.py` shows how each family of the region
  fits the inventory). X1 was the default on the first quotes: flexible vCPU/RAM sizes (80 in São Paulo,
  max 16 vCPU / 128 GiB), so it rarely oversizes. Fixed-ratio families (S7n 1:1/1:2/1:4, C7n 1:2/1:4, M7n 1:8) oversize
  every VM whose ratio they lack.
- Each VM gets the **cheapest flavor of the base family with vCPU ≥ and RAM ≥** the VM that is sold in every chosen
  billing mode, ranked by the **first** chosen mode (RI first when RI was chosen: it is what the customer will pay).
- VMs the base family can't hold well get an **action plan the user accepts** (`fit_plan.py`), never a silent
  choice and no side spreadsheet (the old `No_X1_Fit_Specs.xlsx` was replaced at the architect's request: say which
  VMs they are in the chat and propose options). Groups: ABOVE (no fit; balanced ≤ 4 GiB/vCPU vs memory-heavy) and
  OVERSIZED (fits only 2x+). Plans: A cheapest per spec, B fewest families per group, C = B keeping oversized VMs in
  the base family, X custom family per group. Plan A reproduced the architect's hand choices on past quotes (C-family
  for normal ratios, M-family when RAM is high, e.g. 8 vCPU / 256 GiB → m7n.8xlarge.8 rather than a 64-vCPU C-flavor).
- Alternatives come only from x86 general-purpose types (General Computing, General Computing-plus,
  Memory-optimized, Large Memory). GPU, disk-intensive, ultra-high I/O and Kunpeng (Arm) are never like-for-like
  targets for a VMware VM.
- Every VM outside the base family, or 2x+ oversized, gets an **observation** in Notes. When vCPU or RAM is ≥ 2x the
  VM, the note starts with "ATTENTION" so the customer reviews it.

## 4. Disks
- Quote the **allocated** vDisk capacity (upper bound; thin-provisioned space actually used is lower).
- The disk type is asked; only types sold in the region are offered. Default **General Purpose SSD V2 (capacity
  only)**. GPSSD2 / ESSD2 IOPS and throughput are billed separately and are left out because there is no data to
  size them. Extreme SSD / Ultra-high I/O only when the customer has known IOPS needs (databases).
- Every disk type sold in the region is kept in Price_List so the DiskType input can switch the whole quote.
- Each disk is its own line in the VM sheets; the VM-level cells are merged across its disk lines.

## 5. Billing modes
- Asked as a multiple choice: Pay-per-use (hourly × 730), Monthly package, Yearly package (÷ 12), 1-year RI and
  3-year RI (No Upfront, the only RI payment option the calculator lists for these flavors). All shown **per month**;
  the Summary comparison adds total per 12 months and the commitment total (months × monthly).
- 3-year RI was dropped on the first quotes at the architect's request; it is now an option, not a default.
- **RI can't be combined with yearly disks**, so in RI modes disks are priced **pay-per-use**. Monthly / yearly
  packages use the disk's monthly / yearly package price.
- One Summary table per billing mode (sites, powered-on total, powered-off, total in scope), each repeating
  Compute / Disk / Total. The architect asked for this split explicitly; the comparison table at
  the top is an extra, not a replacement.
- Prices: Linux image = BYOL price for every family (checked on the calculator data). Some families publish RI only
  for the BYOL image, so both images are read and merged per flavor.

## 6. OS licenses — counted, not priced
- The architect decided to **leave license prices out of the skill**: license prices depend on the customer's
  agreements (BYOL, CSP, license-included images) and a reused price from another customer was misleading. The
  first quotes priced Windows Server Datacenter 8-core packs; that was removed.
- Instead, the Summary has a table **"OS licenses to be considered"**, and the report and ADR say it: Windows Server
  VMs, their vCPU, and the **cores to license with the usual minimum of 8 cores per VM** (Microsoft per-core rule;
  the customer's licensing partner confirms), for powered-on and powered-off VMs. RHEL / SUSE are counted as VMs
  (per-VM subscriptions).
- Prices are for Linux/BYOL images, so no OS cost is hidden in the compute price.
- SQL Server, Oracle DB and other software are not visible in RVTools; ask.

## 7. Workbook layout
- Look: white background, Huawei red (C7000B) title band and section rules, dark headers, light banding per VM,
  gridlines off on Summary and Price_List. Inputs are yellow with blue text; list prices blue; formulas black.
  Red fill on a flavor = outside the base family; red Notes = ATTENTION; red OS flag = EOL.
- `Summary`: title, KPI cards (VMs, vCPU, RAM, disk, total per month in the selected mode), inputs as **named
  cells** (DiskType, BillingMode, IncludeOff with drop-downs), assumptions, cost comparison by billing mode + bar
  chart, inventory by site, one cost table per billing mode, VMs outside the base family (accepted plan), OS licenses
  to be considered, VMs by OS family, how to read.
- `VMs_ON` / `VMs_OFF`: a group header row (VM / Huawei compute / Disks / Total) over the column headers. Columns:
  VM data, Target Flavor + flavor size, compute per chosen mode, disk lines with type and cost per chosen mode,
  Total (selected mode), Notes; hidden VM UUID and site helper (for SUMIFS on disk lines).
- `Price_List`: base-family flavors (mapped flavors at the end, red fill) with every billing mode, EVS disk types of
  the region, and the VM sizes in scope with the flavor each one got.
- Hidden `_config` sheet: the answers the workbook was built with (read by verify_quote.py).
- Prices in the VM sheets are INDEX/MATCH formulas on Price_List (the architect also does PROCV/VLOOKUP by hand),
  so editing a flavor or a price reprices everything.

## 8. Huawei calculator data source
- The public calculator (huaweicloud.com/intl/en-us/pricing/calculator.html) is a JavaScript app; WebFetch
  can't read it. `fetch_prices.py` calls the JSON endpoints the page itself uses:
  - `portal-intl.huaweicloud.com/api/calculator/rest/cbc/portalcalculatornodeservice/v4/api/productInfo?urlPath=ecs|evs&tag=general.online.portal&region=<region id>&tab=calc&sign=common`
  - `portal-intl.huaweicloud.com/api/cbc/global/rest/cbc/csbpaymentservice/v1/exchange-rate?currency=BRL`
- LA-São Paulo1 = `sa-brazil-1`. Amounts are USD. RI records carry `RITime` (`nodeData.1_3` = 1 year),
  `perPrice` = monthly, `perEffectivePrice` = hourly.
- Linux image price = BYOL price; OS licenses are counted, not priced (§6).
- RI records carry `RITime` `nodeData.1_3` (1 year) / `nodeData.3_3` (3 years); `perPrice` = monthly. Region ids and
  console names are in `REGIONS` (rvtools_common.py); `fetch_prices.py` stops if the calculator returns another region.

## 9. Things that went wrong before (avoid repeating)
- The quotation xlsx was often **open in Excel** on the user's machine → "Permission denied" on save. The build
  writes to a temp path first, then copies, and asks the user to close the file if the copy fails.
- The session scratchpad was wiped overnight (venvs and scripts gone). Keep anything reusable in the skill or the
  customer folder, not only in scratch space.
- There was no LibreOffice, so formulas could not be recalculated locally. Excel calculates on open
  (`fullCalcOnLoad`), and `verify_quote.py` computes the expected totals independently — report those. (On WSL,
  Excel on Windows can be driven through PowerShell COM to recalculate and export a PDF preview; verify's totals
  matched Excel's to the cent when this was checked.)
- A side spreadsheet for "VMs above X1" was easy to miss and the architect preferred deciding in the conversation:
  hence the action plan in chat (§3).
