# Why the quotation works the way it does

These rules came from building the first real customer quotes with a pre-sales architect. Each has a reason;
keep the reason in mind when a new customer's data doesn't fit the rule.

## Contents
1. Inputs: which RVTools tabs and why
2. Scope: powered-on, powered-off, excluded VMs
3. Compute sizing and flavor choice
4. Disks
5. Billing modes
6. Windows license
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
  decision** (one customer excluded them, others may want them), so the Summary has a Yes/No switch (B12)
  instead of a hard-coded choice.
- Never quoted: **templates** (`Template` = True) and **vCLS** VMs (vSphere Cluster Services agents named
  `vCLS-…`, created by vSphere itself, no disks). They are not workloads and do not exist in the cloud.

## 3. Compute sizing
- Like-for-like: current vCPU and RAM, no right-sizing (that is a later modernization phase; the customer
  wants IaaS first).
- Target family **X1** (flexible vCPU/RAM, 80 sizes in São Paulo, max 16 vCPU / 128 GiB). Pick the **cheapest
  X1 with vCPU ≥ and RAM ≥** the VM.
- VMs above X1 limits: the architect maps them by hand in `No_X1_Fit_Specs.xlsx` (one row per distinct
  vCPU/RAM spec, no repeats). The build pre-fills the **cheapest C7n or M7n that fits**, which reproduced the
  architect's own manual choices on past quotes (C7n for normal ratios, M7n when RAM is high, e.g. 8 vCPU / 256 GiB
  → m7n.8xlarge.8 rather than a 64-vCPU C7n).
- Every mapped VM gets an **observation** in Notes explaining the mapping. When vCPU or RAM is ≥ 2x the VM, the
  note starts with "ATTENTION" so the customer reviews it — C7n/M7n have fixed vCPU:RAM ratios, so a 24 vCPU /
  10 GiB VM ends up paying for 48 GiB.

## 4. Disks
- Quote the **allocated** vDisk capacity (upper bound; thin-provisioned space actually used is lower).
- Default type **General Purpose SSD V2 (capacity only)**. Its IOPS/throughput components are billed
  separately and are left out because there is no data to size them.
- General Purpose SSD and High I/O are kept in Price_List so B10 can switch the whole quote.
- Each disk is its own line in the VM sheets; the VM-level cells are merged across its disk lines.

## 5. Billing modes
- Pay-per-use × 730 (per month), Monthly package (per month), **1-year RI** (No Upfront) per month and as a
  12-month total. **No 3-year pricing** (removed at the architect's request).
- **RI can't be combined with yearly disks**, so in RI modes disks are priced **pay-per-use**. (Yearly data
  disks might be possible but need more analysis.)
- One Summary table per billing mode, each repeating Compute / Disk / Windows license / Total. The architect
  asked for this split explicitly; don't merge the modes back into one wide table.

## 6. Windows license
- Model taken from a customer license quote: **Windows Server 2025 Datacenter, 8-core pack, 1-year term**,
  price per pack per month in BRL, given by the user (`--win-license-brl`). Packs = total Windows cores ÷ 8, rounded up.
- Converted to USD with the Huawei calculator's USD→BRL rate (stored in `meta.json`).
- The license is split between sites by Windows cores so the site rows add up to the pack total.
- It appears only as a column in the Summary cost tables (not as its own table, and not in the per-VM Total).
- Caveat to tell the user: Microsoft usually requires at least 8 cores per VM, which raises the pack count
  when many VMs are small. Always confirm which license quote the price comes from.
- If a customer has SQL Server, that is a separate per-core license (not visible in RVTools); ask.

## 7. Workbook layout
- `Summary`: assumptions (B10 default disk type, B11 billing-mode drop-down, B12 include-powered-off switch),
  totals by site, cost tables per billing mode, VMs by OS family, legend.
- `VMs_ON` / `VMs_OFF`: identical columns A–Z (Z = hidden helper with the site on every disk line so SUMIFS can
  total disk costs; C = hidden VM UUID for traceability).
- `Price_List`: X1 flavors, mapped flavors at the end, EVS disk types, OS licenses, a reference list of the
  vCPU/RAM sizes in scope. Blue = list price, black = formula, yellow = to fill in.
- Prices in the VM sheets are INDEX/MATCH formulas on Price_List (the architect also does PROCV/VLOOKUP by hand),
  so editing a flavor or a price reprices everything.

## 8. Huawei calculator data source
- The public calculator (huaweicloud.com/intl/en-us/pricing/calculator.html) is a JavaScript app; WebFetch
  can't read it. `fetch_prices.py` calls the JSON endpoints the page itself uses:
  - `portal-intl.huaweicloud.com/api/calculator/rest/cbc/portalcalculatornodeservice/v4/api/productInfo?urlPath=ecs|evs&tag=general.online.portal&region=sa-brazil-1&tab=calc&sign=common`
  - `portal-intl.huaweicloud.com/api/cbc/global/rest/cbc/csbpaymentservice/v1/exchange-rate?currency=BRL`
- LA-São Paulo1 = `sa-brazil-1`. Amounts are USD. RI records carry `RITime` (`nodeData.1_3` = 1 year),
  `perPrice` = monthly, `perEffectivePrice` = hourly.
- Linux image price = BYOL price for these families; Windows OS cost is handled by the separate license.

## 9. Things that went wrong before (avoid repeating)
- The quotation xlsx was often **open in Excel** on the user's machine → "Permission denied" on save. Build to a
  temp path first, then copy, and ask the user to close the file if the copy fails.
- The session scratchpad was wiped overnight (venvs and scripts gone). Keep anything reusable in the skill or the
  customer folder, not only in scratch space.
- There was no LibreOffice, so formulas could not be recalculated locally. Excel calculates on open
  (`fullCalcOnLoad`), and `verify_quote.py` computes the expected totals independently — report those.
