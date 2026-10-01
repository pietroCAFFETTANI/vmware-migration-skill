---
name: rvtools-huawei-quotation
description: Turn a customer's RVTools export (VMware inventory .xlsx) into a Huawei Cloud IaaS migration quotation — an Excel workbook (Summary, VMs_ON, VMs_OFF, Price_List) priced from the Huawei price calculator, plus an ADR describing the approach. Use this whenever someone shares RVTools files, a vInfo/vCPU/vMemory/vDisk spreadsheet, or asks to quote, price, size or estimate moving VMware / on-premises VMs to Huawei Cloud (X1, C7n, M7n, EVS, RI, pay-per-use), even if they only say "do the same process as last time for this new customer" or "make the quotation for this RVTools".
---

# RVTools → Huawei Cloud IaaS quotation

Builds a like-for-like IaaS quote: every VM keeps its vCPU/RAM/disk, is mapped to the cheapest Huawei flavor that
fits, and is priced in three billing modes. The deterministic work (reading RVTools, fetching prices, building and
checking the workbook) is done by the bundled scripts so every customer gets the same, verified result. Your job
is the judgment around it: ask the customer-specific questions, review the oddities, write the ADR, and report
honestly.

Read `references/decisions.md` once before starting — it explains *why* each rule exists (powered-off VMs on
their own sheet, RI with pay-per-use disks, no 3-year, Windows license model, …), which you need when a new
customer's data doesn't fit a rule.

Scripts live in `scripts/` next to this file (call it `SK`). They need Python 3 and openpyxl.

## Workflow

### 1. Prepare
```bash
SK=<path to this skill>/scripts
eval "$(bash $SK/ensure_openpyxl.sh)"            # sets PYTHONPATH if openpyxl had to be fetched locally
python3 $SK/fetch_prices.py <customer_dir>/prices   # Huawei ECS/EVS list prices + USD->BRL rate (sa-brazil-1)
```
Save outputs in the customer's folder (next to the RVTools file), not only in scratch space — scratch space can
be wiped between sessions and the user will want to come back to the files.

If `fetch_prices.py` fails (network, API change), say so and stop; don't invent prices. The calculator page
itself can't be read with WebFetch (it's a JavaScript app).

### 2. Look at the inventory and ask the customer-specific questions
Run a first build with defaults (step 3) or read `quote_facts.json`, then tell the user what you found: number of
sites, VMs powered on / off, excluded templates and vCLS VMs, OS mix (Windows share, EOL versions), VMs above X1
limits. Then ask, in one go (AskUserQuestion if available), only what you can't decide yourself:

- **Powered-off VMs:** count them in the totals now, or keep them on VMs_OFF only? (default: keep separate, B12 = No)
- **Windows license price:** the price per Windows Server Datacenter 8-core pack per month (BRL), from the
  customer's or partner's license quote — or none if the customer brings its own licenses. Only matters if there
  are Windows VMs; without a price the license cell in Price_List stays yellow (to fill in).
- **Site labels** when several RVTools files are given and their Datacenter values are anonymized or identical.
- **Region** only if the user hints at something other than LA-São Paulo1.

### 3. Build
```bash
python3 $SK/build_quote.py --rvtools "<file1.xlsx>[::SITE]" [--rvtools "<file2.xlsx>::SITE2"] \
  --customer "<Customer>" --out-dir "<customer_dir>" --prices-dir "<customer_dir>/prices" \
  --win-license-brl <BRL per 8-core pack per month> --win-license-source "<where the price came from>" --include-off No
```
Outputs in `--out-dir`:
- `<Customer>_VMware_Quotation.xlsx` — Summary / VMs_ON / VMs_OFF / Price_List (layout in references/decisions.md §7)
- `No_X1_Fit_Specs.xlsx` — one row per distinct vCPU/RAM spec above X1 limits (16 vCPU / 128 GiB), column E
  pre-filled with the cheapest C7n/M7n that fits. The user may edit column E; re-run the same command to apply
  (existing edits are kept, a blank cell leaves that spec unpriced on purpose).
- `quote_facts.json` — numbers for the ADR.

If saving fails with "Permission denied", the workbook is open in Excel: ask the user to close it and re-run.

### 4. Verify (always)
```bash
python3 $SK/verify_quote.py --workbook "<out>/<Customer>_VMware_Quotation.xlsx" \
  --rvtools "<file1.xlsx>[::SITE]" ... --prices-dir "<customer_dir>/prices"
```
It re-reads RVTools and the price snapshot independently, checks every VM, disk line, flavor choice, price and
formula, and prints the totals Excel will show (there is usually no Excel/LibreOffice to recalculate locally).
Fix anything it reports before handing over — a RESULT other than OK means the quote is not ready.

### 5. Review the mapped VMs
Read the Notes of VMs above X1 limits (ATTENTION = vCPU or RAM ≥ 2x the VM). Tell the user which ones are
oversized and by how much; they may want another flavor (edit `No_X1_Fit_Specs.xlsx`, re-run 3 and 4).

### 6. Write the ADR
Fill `assets/adr_template.md` into `<customer_dir>/ADR-001-cloud-migration-quotation-strategy.md` using
`quote_facts.json` and the verify output. Replace every `{PLACEHOLDER}`; drop rows that don't apply. Keep it
short and factual; customer-specific risks go in Consequences.

### 7. Report
Tell the user, concisely: files written and where; VM / vCPU / RAM / disk totals (on and off); excluded VMs and
why; the mapped VMs and ATTENTION cases; the expected totals per billing mode from verify (state they are computed
independently and Excel shows them on open); open items (license price confirmation, EOL OSes, unclassified
environments, disk tier unknown). Don't claim more than was checked.

## Adapting
- New requests from the user override these defaults (e.g. a different disk type: `--disk-type`, other flavor
  families: edit the mapping file). If a change should become the new default for every customer, update the
  scripts and `references/decisions.md` so the skill keeps the knowledge.
- Things RVTools can't tell you — disk tier, IOPS, installed databases (SQL Server, Oracle), real CPU/RAM use —
  must be asked of the customer, not assumed.
