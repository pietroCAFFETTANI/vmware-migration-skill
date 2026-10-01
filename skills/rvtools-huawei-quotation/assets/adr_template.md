# ADR-001: Quotation approach for migrating {CUSTOMER}'s VMware VMs ({SITES}) to Huawei Cloud

- **Status:** Proposed
- **Date:** {DATE}
- **Target:** Huawei Cloud, region {REGION_NAME}
- **Inputs:** {RVTOOLS_FILES} ({ENV_SUMMARY: RVTools version, vCenter version, clusters / hosts / cores if known})

## 1. Context

{CUSTOMER} runs {N_SITES} VMware site(s) ({SITES}) and wants a quotation for moving its VMs to Huawei Cloud. Only three RVTools tabs are needed for the quote:

| Tab | What we take from it | Key columns |
|---|---|---|
| **vCPU** | vCPUs per VM, power state, OS | `VM`, `Powerstate`, `CPUs`, `OS according to the VMware Tools`, `OS according to the configuration file`, `VM UUID` |
| **vMemory** | RAM per VM | `VM UUID`, `Size MiB` |
| **vDisk** | Disk size per VM (one row per disk) | `VM UUID`, `Capacity MiB` |

The three tabs are joined on **`VM UUID`**. {ANONYMIZATION_NOTE: say whether VM names are anonymized}

### 1.1 Totals (from the three tabs)

| Site | State | VMs | vCPU | RAM (GiB) | Disk (TiB) | Disks |
|---|---|---|---|---|---|---|
{ROWS: one row per site for powered-on VMs, then "Powered-on total", then "Powered-off (VMs_OFF)"}

Excluded from the RVTools data: {EXCLUDED: templates, vCLS agent VMs — explain they are not workloads}.

### 1.2 Operating systems

| OS family | Powered on | Powered off | Notes |
|---|---|---|---|
{ROWS: from quote_facts.json fam_flag_on / os_on / os_off; call out EOL versions and licensed OSes}

The OS comes from `OS according to the VMware Tools`; when that is empty ({TOOLS_OS_MISSING} VMs) it falls back to `OS according to the configuration file`.

## 2. Decision

1. **Scope:** quote the **powered-on VMs ({N_ON})**. The **powered-off VMs ({N_OFF})** are priced on a separate sheet (`VMs_OFF`) and only enter the totals when the customer asks for them (Summary switch B12 = {INCLUDE_OFF}).
2. **Sizing (like-for-like):**
   - **Compute:** each VM keeps its current vCPU and RAM, mapped to the cheapest Huawei **X1** flavor with at least that vCPU and RAM.
   - **VMs above X1 limits** ({X1_MAX}): {N_NO_FIT_VMS} VMs, {N_NO_FIT_SPECS} distinct specs, listed in `No_X1_Fit_Specs.xlsx` and mapped to {MAPPING_SUMMARY: e.g. "the cheapest C7n/M7n that fits: c7n.6xlarge.2 (6 VMs), …"}. Each one has an observation explaining any oversizing; {N_ATTENTION} are flagged ATTENTION (2x or more above the VM).
   - **Disks:** total vDisk capacity on EVS **{DISK_TYPE}**, capacity price only. Provisioned IOPS and throughput aren't quoted because RVTools has no IOPS or throughput data.
3. **OS:** each VM carries its OS into the quote. EOL: {EOL_SUMMARY}. Licensed: {LICENSED_SUMMARY}.
4. **Windows license:** Windows Server 2025 Datacenter, 8-core pack, 1-year term, at {LICENSE_PRICE_TEXT} ({LICENSE_SOURCE}), converted at {FX_RATE} BRL per USD (Huawei calculator rate, effective {FX_DATE}). Packs = total Windows cores ÷ 8, rounded up: {WIN_CORES_ON} cores → {WIN_PACKS_ON} packs (powered-on).
5. **Quotation spreadsheet** (`{WORKBOOK}`):
   - **`VMs_ON` / `VMs_OFF`:** one line per disk of each VM, with Site, VM, Environment, OS, vCPU, RAM, disks, target flavor, compute and disk prices, a Total per VM, and Notes.
   - **`Price_List`:** Huawei list prices for the X1 flavors, the mapped flavors, the EVS disk types and the Windows license.
   - **`Summary`:** assumptions (default disk type B10, billing-mode drop-down B11, include-powered-off switch B12), totals by site, one cost table per billing mode (compute, disk, Windows license, total; powered-on, powered-off and total in scope), VMs by OS family.
6. **Pricing modes:** pay-per-use × 730 and monthly package (per month); 1-year RI (No Upfront), per month and as a 12-month total. With RI, disks are priced **pay-per-use**, because RI can't be combined with yearly disks. No 3-year pricing. Huawei {REGION_NAME} list prices in USD, retrieved {PRICE_DATE}.

### 2.1 Indicative totals (powered-on, USD, from verify_quote.py)

| Billing mode | Compute | Disk | Windows license | Total |
|---|---|---|---|---|
{ROWS: Pay-per-use x730 /month, Monthly package /month, 1-year RI /month, 1-year RI 12-month; add a powered-off line if relevant}

## 3. Consequences

**Positive**
- The same method is used for every customer, so quotes are comparable and repeatable.
- Every price line maps back to one VM in the RVTools file.

**Negative**
- Like-for-like sizing reproduces on-premises overprovisioning. vDisk capacity is the allocated size, not the space used, so the quote is an upper bound.
- {CUSTOMER_SPECIFIC_RISKS: e.g. Windows license share of the total and whether its price is confirmed, ATTENTION VMs, EOL OSes, unclassified environments}

## 4. Out of scope (for this quotation)

- Network, security, backup, DR and managed-service redesign.
- Migration effort and tooling cost.
- Performance-based right-sizing.
- {OTHER: excluded templates / vCLS VMs; powered-off VMs if B12 = No; OS upgrades for EOL systems}
