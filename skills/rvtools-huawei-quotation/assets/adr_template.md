# ADR-001: {CUSTOMER} - {PROJECT}: quotation approach for migrating the VMware VMs ({SITES}) to Huawei Cloud

- **Status:** Proposed
- **Date:** {DATE}
- **Target:** Huawei Cloud, region {REGION_NAME} ({REGION_ID})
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

1. **Scope:** quote the **powered-on VMs ({N_ON})**. The **powered-off VMs ({N_OFF})** are priced on a separate sheet (`VMs_OFF`) and only enter the totals when the customer asks for them (Summary input IncludeOff = {INCLUDE_OFF}).
2. **Sizing (like-for-like):**
   - **Compute:** each VM keeps its current vCPU and RAM, mapped to the cheapest flavor of the base family **{FAMILY}** ({FAMILY_TYPE}, chosen by {CUSTOMER_OR_ARCHITECT}) with at least that vCPU and RAM, ranked by {RANK_MODE} price. {WHY_FAMILY: e.g. "X1 has flexible sizes, so it fits N of M VMs without 2x oversizing"}.
   - **VMs the base family can't hold** (largest {FAMILY}: {FAMILY_MAX}): {N_MAPPED_VMS} VMs, {N_MAPPED_SPECS} distinct specs, mapped per the accepted action plan **{PLAN_LABEL}** ({PLAN_SUMMARY: e.g. "balanced specs → C6s, memory-heavy → M7n"}; alternatives considered: {OTHER_PLANS_WITH_COST}). Each one has an observation in Notes; {N_ATTENTION} VMs are flagged ATTENTION (2x or more above the VM).
   - **Disks:** total vDisk capacity on EVS **{DISK_TYPE}**, capacity price only. {DISK_NOTE: for SSD V2 types, "Provisioned IOPS and throughput aren't quoted because RVTools has no IOPS or throughput data."}
3. **OS:** each VM carries its OS into the quote. EOL: {EOL_SUMMARY}. Licensed: {LICENSED_SUMMARY}.
4. **OS licenses: not included in the prices.** They must be considered by the customer (BYOL or license-included images): Windows Server {WIN_VMS_ON} VMs, {WIN_CORES_ON} vCPU, **{WIN_CORES_MIN8_ON} cores to license** with the usual minimum of 8 cores per VM (powered-on); RHEL {RHEL_VMS} VMs, SUSE {SUSE_VMS} VMs (per-VM subscriptions). SQL Server and other software are not visible in RVTools.
5. **Quotation spreadsheet** (`{WORKBOOK}`):
   - **`VMs_ON` / `VMs_OFF`:** one line per disk of each VM, with Site, VM, Environment, OS, vCPU, RAM, disks, target flavor, compute and disk prices per billing mode, a Total per VM, and Notes.
   - **`Price_List`:** Huawei list prices for the {FAMILY} flavors, the mapped flavors, and the EVS disk types of the region.
   - **`Summary`:** KPI cards, inputs (DiskType, BillingMode, IncludeOff), assumptions, cost comparison by billing mode, totals by site, one cost table per billing mode (compute, disk, total; powered-on, powered-off and total in scope), VMs outside the base family, OS licenses to be considered, VMs by OS family.
6. **Pricing modes:** {MODES} — all per month, with 12-month and commitment totals in the Summary. With RI, disks are priced **pay-per-use**, because RI can't be combined with yearly disks. Huawei {REGION_NAME} list prices in USD, retrieved {PRICE_DATE}.

### 2.1 Indicative totals (powered-on, USD per month, from verify_quote.py)

| Billing mode | Compute | Disk | Total / month | Total / 12 months |
|---|---|---|---|---|
{ROWS: one per chosen billing mode; add the 3-year commitment total for 3-year RI; add a powered-off line if relevant}

## 3. Consequences

**Positive**
- The same method is used for every customer, so quotes are comparable and repeatable.
- Every price line maps back to one VM in the RVTools file.

**Negative**
- Like-for-like sizing reproduces on-premises overprovisioning. vDisk capacity is the allocated size, not the space used, so the quote is an upper bound.
- {CUSTOMER_SPECIFIC_RISKS: e.g. OS licenses not priced (cores to license), ATTENTION VMs, EOL OSes, unclassified environments}

## 4. Out of scope (for this quotation)

- Network, security, backup, DR and managed-service redesign.
- Migration effort and tooling cost.
- Performance-based right-sizing.
- {OTHER: excluded templates / vCLS VMs; powered-off VMs if IncludeOff = No; OS upgrades for EOL systems}
