# Azure Monthly Cost Report

`Get-AzureCostReport.ps1` collects Azure cost **month by month** (by default the last 12 complete months for every subscription you can see). It writes large CSV datasets and an **Excel cost-analysis workbook** with a summary, raw data, pivot tables, breakdowns, optimization findings, anomalies and a 12-month trend forecast.

It is read-only and needs **no storage account**. It is built for large estates (it was designed for 900+ subscriptions and 250K+ resources) and supports checkpoint/resume and offline re-runs of the analysis.

---

## Contents

- [What you get](#what-you-get)
- [How it works (and why)](#how-it-works-and-why)
- [Requirements](#requirements)
- [Permissions](#permissions)
- [Quick start](#quick-start)
- [Recommended run for large estates](#recommended-run-for-large-estates)
- [Parameters](#parameters)
- [Examples](#examples)
- [Output](#output)
- [Performance and scale](#performance-and-scale)
- [Resume and rebuild](#resume-and-rebuild)
- [Data notes and limitations](#data-notes-and-limitations)
- [Security and privacy](#security-and-privacy)
- [Testing](#testing)
- [Troubleshooting](#troubleshooting)
- [License](#license)

---

## What you get

**Excel workbook** (`AzureCostReport_<timestamp>.xlsx`). Tabs, in order:

| Tab | Contents |
|---|---|
| **Summary** | Key metrics: total, average, first vs last month, peak and lowest month, forecast, resource counts, new/stopped resources, Pareto 80%, non-resource charges, cost of deleted resources, untagged share, orphan cost, Advisor savings, reconciliation. Also a monthly cost table and chart, and the top 10 subscriptions, resource groups, resource types, services and management groups. |
| **RawData** (`RawData_2`… when needed) | One row per resource × meter category × currency with a column per month, plus subscription, management group, resource group, type, name, location, SKU, status (Active/New/Stopped), whether it still exists, orphan finding and tag columns. Sorted by cost. |
| **BySubscription** | Pivot table: subscriptions × months (filters: management group, currency). |
| **ByResourceGroup** | Pivot table: subscription → resource group × months. |
| **ByManagementGroup** | Pivot table: management group → subscription × months. |
| **ByResourceType / ByMeterCategory / ByLocation** | Cost per month, total, share and first→last change. |
| **ByTag** | Cost per value of each tag in `-TagName`, including `(untagged)`. |
| **PricingAndCharges** | Cost by pricing model (OnDemand/Reservation/SavingsPlan/Spot), charge type (Usage/Purchase/UnusedReservation…), publisher type (Azure/Marketplace), and pay-as-you-go equivalent vs billed cost when available. |
| **Optimization** | Possibly orphaned or idle resources (unattached disks, unused public IPs, empty App Service plans, stopped-not-deallocated VMs, old snapshots, empty load balancers/app gateways, NAT gateways without subnets) with their cost, plus Azure Advisor cost recommendations. |
| **NewAndStopped** | Top new resources and resources whose cost stopped. |
| **Anomalies** | Month-over-month spikes and drops above the thresholds (`-AnomalyPercent` **and** `-AnomalyMinAmount`). |
| **Reconciliation** | Detail totals vs Cost Management scope totals per subscription and month. |
| **Subscriptions** | Scope audit: every subscription in scope, its state, offer, management group and collection status. |
| **RunInfo** | Parameters, scope, counts, timings and caveats. |
| **Errors** | Only present when something failed or produced a warning. |
| **PivotSource** | Aggregated data the pivots use (you can build your own pivots from it). |
| **TrendForecast** (last tab) | Monthly actuals plus a **12-month forecast** (linear trend with a 95% prediction interval, and a run-rate) with a chart and model statistics. Then the **top 10 resources with the largest cost increase** and the **top 10 with the largest reduction**, each with the resource type on the left and one column per month showing that month's change. The same tables follow for resource types and subscriptions, and finally the trend by resource type and by subscription. |

**CSV files** (in `output\`), all at full detail:
`CostByResource_Monthly_Wide.csv`, `CostByResource_Monthly_Long.csv`, every breakdown, mover, forecast and anomaly table, `Orphans.csv`, `Advisor.csv`, `Reconciliation.csv`, `CollectionJobs.csv`, `Errors.csv`.

**Raw data** (in `data\`): the original Cost Details line-item files (every column Microsoft provides: meter, pricing, tags, reservations, benefits…), Query API pages, and the Resource Graph inventory (`resources.csv`, including tags as JSON) and Advisor exports.

---

## How it works (and why)

```
Preflight ─► Scope (Resource Graph) ─► Cost collection ─► Inventory + Advisor (Resource Graph) ─► Aggregation (compiled engine) ─► CSV + Excel
```

Azure limits drive the design:

| Limit | Impact |
|---|---|
| The Cost Management **Query API** is throttled per **tenant** at 600 query-processing units (QPU) per hour, where 1 QPU = 1 month of data ([docs](https://learn.microsoft.com/azure/cost-management-billing/costs/manage-automation#data-latency-and-rate-limits)). Grouping by resource only works at subscription or resource-group scope. | Resource-level costs for 900 subscriptions × 12 months need at least 10,800 QPU, which is **18+ hours**. The Query engine is therefore only used for small scopes. |
| The **Cost Details API** (asynchronous line-item reports) covers 1 month per report, at most 13 months back, for EA and MCA ([docs](https://learn.microsoft.com/azure/cost-management-billing/automate/get-small-usage-datasets-on-demand)). | At **billing scope**, one report per month covers the whole estate (12 reports). Files download straight to disk from links Microsoft provides, so **no storage account of yours** is involved. |

Two collection engines:

- **CostDetails**: used automatically for more than `-QueryEngineMaxSubscriptions` (default 25) subscriptions, or whenever `-CostDetailsScope` is given. It runs one report per billing scope (recommended) or per subscription per month. If a subscription's offer does not support Cost Details (for example pay-as-you-go or some CSP offers), that subscription-month **falls back to the Query API automatically**.
- **Query**: one request per subscription per month, grouped by `ResourceId` + `MeterCategory`. Monthly chunks minimize QPU use. A built-in limiter keeps usage under `-QpuBudgetPercent` of the tenant quota, and calls per scope are limited as well. Pages are followed via `nextLink`.

Other mechanics:
- All HTTP calls run through an asynchronous scheduler with bounded concurrency. It honors `Retry-After` and the Cost Management/Consumption/Resource Graph throttling headers, pauses the whole tenant on QPU throttling, uses exponential backoff with jitter, and does not retry 400/403.
- A **compiled C# engine** (`CostReportEngine.cs`) streams the CSVs and aggregates them into compact `double[]` arrays rather than PowerShell objects. In testing it aggregated about 3.6M line items in 40 s with a peak working set under 2 GB.
- The **Resource Graph** inventory is collected with full skip-token paging per subscription batch (count query first, checks for duplicate or repeated tokens, and drift reporting). It adds SKU, current tags, existence (to identify deleted resources) and orphan heuristics.
- **Reconciliation**: an inexpensive scope-level Query (grouped by subscription and charge type; about 1 QPU per month) is compared with the detail totals.

---

## Requirements

| Item | Notes |
|---|---|
| PowerShell **7.2+** (64-bit) | Windows, Linux or macOS. Windows PowerShell 5.1 is not supported. |
| `CostReportEngine.cs` | Must sit next to the script; it is compiled at runtime. |
| **ImportExcel 7.8+** | `Install-Module ImportExcel -Scope CurrentUser`. Not needed with `-SkipExcel`. Excel itself is not required. |
| **Az.Accounts** *or* **Azure CLI** | Used only to obtain an ARM access token. Sign in with `Connect-AzAccount -Tenant <id>` or `az login --tenant <id>`. |
| Disk | Billing-scope Cost Details for a large estate can be **tens of GB** per year of data. |
| Memory | 16 GB+ recommended for 250K+ resources with the Excel workbook. |

---

## Permissions

All access is **read-only**.

| Data | Role |
|---|---|
| Subscription discovery, inventory, Advisor (Resource Graph) | **Reader** on the subscriptions or management group (ideally the tenant root management group). |
| Per-subscription cost (Query / Cost Details) | **Cost Management Reader** (or Reader) on each subscription. |
| Billing-scope Cost Details (`-CostDetailsScope`) | **EA**: Enterprise Administrator (read-only) or an enrollment reader role on the billing account. **MCA**: Billing account/profile **reader**. |
| Scope summary / reconciliation (optional) | Cost Management Reader on the management group (EA/PAYG), or a billing reader role on the billing scope. Without it, `-CheckOnly` shows a **Warn** and the run skips these queries; the cost data is unaffected. |

> What you see is limited by RBAC. Subscription-scope collection includes only the subscriptions this identity can see. Billing-scope collection includes everything billed to that scope.

---

## Quick start

```powershell
# 1. Sign in (either tool)
Connect-AzAccount -Tenant <tenant-id>          # or: az login --tenant <tenant-id>

# 2. Check prerequisites only (no data collected; about 1 QPU used for an access probe)
.\Get-AzureCostReport.ps1 -CheckOnly

# 3. Run (defaults: last 12 complete months, all visible subscriptions, AmortizedCost)
.\Get-AzureCostReport.ps1
```

Output goes to a new folder under the current directory: `.\AzureCostReport_<yyyyMMddTHHmmssZ>\`.

---

## Recommended run for large estates

For hundreds of subscriptions, **use billing scope**:

```powershell
# -CheckOnly lists the billing accounts visible to you
.\Get-AzureCostReport.ps1 -CheckOnly

# EA enrollment
.\Get-AzureCostReport.ps1 -CostDetailsScope '/providers/Microsoft.Billing/billingAccounts/<enrollmentNumber>'

# MCA billing profile(s)
.\Get-AzureCostReport.ps1 -CostDetailsScope '/providers/Microsoft.Billing/billingAccounts/<id>/billingProfiles/<profileId>'
```

- Without `-SubscriptionId`/`-ManagementGroupId`, everything billed to the scope is included, even subscriptions you cannot see in Resource Graph (their management group shows as `(unknown)`).
- With `-ManagementGroupId`/`-SubscriptionId`, the billing data is filtered locally to those subscriptions.
- Duplicate scopes are removed, and nested scopes (for example a billing account **and** one of its profiles) are rejected because they would double count. The script cannot detect overlap between unrelated scope types, such as a billing scope and a `/subscriptions/...` scope, so do not mix them.

Without billing access, the script uses per-subscription Cost Details: `subscriptions × months` report jobs (about 10,800 for 900 × 12) running in parallel (`-MaxConcurrentReports`). This works, but expect many hours. Use `-ResumePath` if it is interrupted.

---

## Parameters

### Scope
| Parameter | Default | Description |
|---|---|---|
| `-TenantId` | signed-in tenant | Tenant for token requests. |
| `-ManagementGroupId` | – | One or more management group IDs (includes descendants). |
| `-SubscriptionId` | all visible | Explicit subscriptions. |
| `-ExcludeSubscriptionId` | – | Subscriptions to skip. |
| `-ExcludeDisabledSubscriptions` | off | Skip Disabled/Deleted subscriptions. By default they are included because they may have historical cost. |

### Filters
Values are case-insensitive. `*` and `?` wildcards are applied locally. Exact values are also sent to the Query API to reduce data.

How filters work with the **Query engine** (and Cost Details → Query fallback): Query API rows contain only `ResourceId` plus **one** extra dimension and no tags.
- `-Location`, or a wildcard on `-MeterCategory`/`-PricingModel`/`-ChargeType`/`-PublisherType`, switches the extra dimension to the one needed so the filter can be applied.
- If two such filters are combined, or a tag filter uses wildcards, the Query engine refuses to run (use `-Engine CostDetails` or exact values), and the Cost Details fallback is disabled so results are never silently unfiltered.
- When any filter can only be applied locally, reconciliation and scope-level breakdowns are skipped because they would show unfiltered totals.

| Parameter | Example |
|---|---|
| `-ResourceGroupName` | `'rg-prod-*'` |
| `-ResourceType` | `'microsoft.compute/virtualmachines','microsoft.sql/*'` |
| `-Location` | `'eastus','westeurope'` (local only; uses billing or inventory location) |
| `-MeterCategory` | `'Virtual Machines','Storage'` |
| `-PricingModel` | `'OnDemand','Reservation','SavingsPlan','Spot'` |
| `-ChargeType` | `'Usage','Purchase'` |
| `-PublisherType` | `'Azure','Marketplace'` |
| `-Tag` | `@{ Environment = 'Prod','Production'; CostCenter = '*' }` |

### Time
| Parameter | Default | Description |
|---|---|---|
| `-Months` | 12 | Number of **complete** months. The Cost Details API allows at most 13 months back. |
| `-EndMonth` | previous month | Last month (`yyyy-MM`). |
| `-IncludeCurrentMonth` | off | Adds the month to date (marked partial and excluded from trends and forecast). |
| `-CostType` | `AmortizedCost` | Or `ActualCost`. |

### Collection
| Parameter | Default | Description |
|---|---|---|
| `-Engine` | `Auto` | `CostDetails`, `Query` or `Auto`. |
| `-CostDetailsScope` | – | One or more billing scopes (see above). |
| `-QueryEngineMaxSubscriptions` | 25 | `Auto` uses the Query engine up to this many subscriptions. |
| `-NoQueryFallback` | off | Disable the Cost Details → Query fallback. It is also disabled automatically when filters cannot be applied to Query data. |
| `-QuerySecondaryDimension` | `MeterCategory` | Second grouping for the Query engine (`ServiceName`, `ResourceLocation`, `PricingModel`, `ChargeType`, `None`). |
| `-SummaryScope` / `-SkipScopeSummary` | auto | Scope(s) for reconciliation and breakdowns. Default: billing scope, then management group(s), then the tenant root group. The prerequisite check tests access first; scopes you cannot read are skipped with one warning. |
| `-SkipInventory` / `-SkipAdvisor` | off | Skip the Resource Graph enrichment. |
| `-AuthMode` | `Auto` | `AzPowerShell` or `AzCli`. |
| `-ResourceManagerUrl` | public cloud | For example `https://management.usgovcloudapi.net`. |
| `-MaxConcurrency` | 8 | Concurrent API calls. |
| `-MaxConcurrentReports` / `-MaxReportsPerScope` | 12 / 2 | Concurrent Cost Details reports. |
| `-MaxConcurrentDownloads` | 4 | Concurrent report downloads. |
| `-QpuBudgetPercent` | 80 | Share of the tenant QPU quota this run may use. |
| `-MaxCallsPerScopePerMinute` | 4 | Query API calls and Cost Details submissions per scope per minute (polls are paced separately by `Retry-After`). |
| `-MaxRetries` / `-RequestTimeoutSeconds` | 8 / 300 | Retry and timeout policy. |
| `-ArgSubscriptionBatchSize` | 200 | Subscriptions per Resource Graph request. |

### Analysis and output
| Parameter | Default | Description |
|---|---|---|
| `-TagName` | Environment, Owner, CostCenter, Application | Tag columns and ByTag tables. |
| `-TopN` | 10 | Size of the increase and reduction tables. |
| `-RankingMethod` | `LastVsFirst` | Or `Avg3` (average of the last 3 vs the first 3 months, less sensitive to one-off months). |
| `-ForecastMonths` | 12 | Forecast horizon. |
| `-AnomalyPercent` / `-AnomalyMinAmount` | 25 / 100 | Both must be exceeded. |
| `-OutputPath` | current directory | Parent folder for the run folder. |
| `-SkipExcel` | off | CSV only. |
| `-MaxExcelRawRows` | 300,000 | Rows in RawData (top by cost); the CSV always has everything. More than 1,048,575 rows spill into `RawData_2`. Raising this increases memory use (EPPlus keeps the whole workbook in memory; plan for about 6 GB per million rows). |
| `-MaxPivotSourceRows` | 500,000 | Maximum rows in PivotSource. Aggregation coarsens automatically (dropping location/meter, then resource type, then resource group) to fit. |
| `-ResumePath` / `-RebuildFromPath` | – | See below. |
| `-CheckOnly` | off | Preflight only. |

---

## Examples

```powershell
# Production management group, VMs only, Prod-tagged, 6 months
.\Get-AzureCostReport.ps1 -ManagementGroupId 'mg-prod' -ResourceType 'microsoft.compute/virtualmachines' -Tag @{ Environment = 'Prod' } -Months 6

# A few subscriptions, actual (invoice-style) cost, including month to date
.\Get-AzureCostReport.ps1 -SubscriptionId $s1,$s2 -CostType ActualCost -IncludeCurrentMonth

# A fiscal year ending in June 2026, top 20 movers, ranking robust to one-off months
.\Get-AzureCostReport.ps1 -CostDetailsScope $billing -EndMonth 2026-06 -TopN 20 -RankingMethod Avg3

# Write to a big data disk and skip Excel
.\Get-AzureCostReport.ps1 -CostDetailsScope $billing -OutputPath 'D:\CostReports' -SkipExcel
```

> When calling through `pwsh -File`, an array argument such as `-TagName A,B` arrives as a single string. Run the script from a PowerShell prompt, or use `pwsh -Command "& .\Get-AzureCostReport.ps1 -TagName 'A','B'"`.

---

## Output

```
AzureCostReport_20261130T193000Z\
├── AzureCostReport_20261130T203512Z.xlsx   # published only after a successful save
├── run.json                                # configuration, status (Collecting/Completed/Partial/Failed/Interrupted), stats
├── run.log
├── subscriptions.csv                       # scope audit
├── output\                                 # analysis CSVs (see above)
└── data\
    ├── costdetails\<scope>\<yyyy-MM>\part_000.csv, _SUCCESS.json   # raw line items as downloaded
    ├── query\<subscriptionId>\<yyyy-MM>.csv(.done)
    ├── scope\<dimension>\<scope>_<yyyy-MM>.csv(.done)
    └── inventory\resources.csv(.done), advisor.csv
```

The status is **Partial** when any required collection job failed. The Summary tab says so, failures are listed in `Errors`, and you can finish the run with `-ResumePath`.

---

## Performance and scale

Measured on a workstation with a synthetic estate of 900 subscriptions, 250K resources, 12 months and 3.57M line items (930 MB):

| Step | Time |
|---|---|
| Aggregation (compiled engine) | 40 s (≈ 90K rows/s, ≈ 23 MB/s) |
| CSV outputs | 4 s |
| Excel (300K RawData rows + pivots + all tabs, 33 MB) | 30 s |
| **Total offline rebuild** | **87 s, peak working set 1.9 GB** |

Real Cost Details files have **daily** rows, often 10–40× more rows than the monthly aggregate. Budget about 1 minute of aggregation per ~5M rows. Collection time is dominated by Azure:

| Approach | Rough duration (900 subs × 12 months) |
|---|---|
| Cost Details at billing scope | 12 reports, minutes to a few hours depending on size (download is usually the long part) |
| Cost Details per subscription | 10,800 report jobs, many hours (bounded by `-MaxConcurrentReports` and service throttling) |
| Query engine | ≥ 18–23 h (tenant QPU quota); not recommended at this scale |

Tips: use billing scope; run near the data (for example an Azure VM in the same geography) on a machine that won't sleep; use a fast local disk with plenty of space; keep `-MaxExcelRawRows` at the 300,000 default unless you have plenty of RAM; the CSVs always contain everything.

---

## Resume and rebuild

- `-ResumePath <run folder>` continues an interrupted or partial run. Completed months and subscriptions are skipped based on their `.done`/`_SUCCESS.json` markers. Those markers are **validated**: every report file must exist with the recorded size, otherwise that month is collected again. Scope, filters and the time window come from `run.json`.
- `-RebuildFromPath <run folder>` rebuilds the CSVs and workbook **offline** from the downloaded data, with no Azure calls. Use it to change `-TopN`, `-RankingMethod`, anomaly thresholds, `-ForecastMonths` or `-MaxExcelRawRows` without collecting again. If any data file is missing or truncated, the rebuilt report is marked **Partial**; use `-ResumePath` to download it again.

---

## Data notes and limitations

- **Amortized vs actual**: amortized cost spreads reservation and savings plan purchases over their term, which is best for trends. Actual cost shows purchases in the month they were bought.
- Trends, forecasts, movers and anomalies use **complete months only**. Recent months can still change until invoices are final, and data refreshes about every 4 hours.
- **Currency**: analysis uses the dominant billing currency. Other currencies stay in RawData, PivotSource and the CSVs but are not converted.
- **Tags**: Cost Details provides tags *as billed*. The Query engine relies on *current* Resource Graph tags, and deleted resources have none. Resource-group tags are only included if Cost Management tag inheritance is enabled.
- **Charges without a resource ID** (marketplace, reservation or savings plan purchases, support) appear as `(non-resource charges)`.
- **Location filter** compares the billing location (Cost Details `ResourceLocation`, or the Query `ResourceLocation` dimension) and falls back to the inventory location. Names are compared lowercase without spaces, so `East US` and `eastus` match, but differently worded regions in billing data (for example `US East`) do not. Rows with an unknown location are excluded when `-Location` is used.
- **Forecast**: linear least squares with a 95% prediction interval, plus a run-rate. It cannot model seasonality, planned changes or price changes; check R²/MAPE on the TrendForecast tab.
- **Orphan findings** are heuristics and **Advisor savings** options can overlap (for example 1-year vs 3-year reservations). Validate before acting.
- Resource Graph is eventually consistent; count drift is reported as a warning.
- Management group cost queries are not supported for MCA, so reconciliation may be skipped there (it is reported as a warning, and the data is unaffected).

---

## Security and privacy

- Read-only: no Azure resources are changed. Tokens are kept in memory and never written to disk or logs. The bearer token is **never** sent to report download (SAS) links.
- Output contains confidential business data (costs, names, tags, IDs). Keep run folders out of source control (see `.gitignore`) and share them carefully.
- Values are written to Excel as literal text, never as formulas. Generated CSV text cells starting with `= + - @` are prefixed with `'`. Raw Cost Details files are kept exactly as Microsoft provides them; open them with care.

---

## Testing

The offline test suite never contacts Azure. It runs a local mock of ARM, Resource Graph, Cost Management Query, Cost Details reports and blob downloads, plus a fake `az` CLI.

```powershell
pwsh -File .\tests\Invoke-Tests.ps1             # unit + integration (≈ 3 minutes)
pwsh -File .\tests\Invoke-Tests.ps1 -UnitOnly   # engine unit tests only
```

Covered: CSV parsing edge cases (quotes, embedded newlines, blank lines, bad numbers), EA/MCA date and tag formats, filters and wildcards, Query page conversion and malformed responses, forecast math, throttle header handling, Resource Graph paging beyond 1,000 rows, Query `nextLink` paging, `$top` rejection recovery, tenant-wide 429 retry, Query `204 No Content`, Cost Details submit/poll/download with size verification, fallback to Query, billing scope, rejection of nested billing scopes and of filters the Query engine cannot apply, totals matched to independently computed values, reconciliation, top movers and anomalies, partial failure and resume, detection and re-download of missing report files, offline rebuild with the mock stopped, workbook structure (tab order, pivot tables refreshing on open, report filters below the title, no formulas), **pivot tables actually rendering in Excel** (when Excel is installed; skipped otherwise), denied summary scope detected by the access check, single warning and no retries when a scope is denied mid-run, and formula-injection handling.

---

## Troubleshooting

| Symptom | Likely cause | Fix |
|---|---|---|
| `No usable Azure authentication context` | Not signed in, or the wrong tool | `Connect-AzAccount -Tenant <id>` or `az login --tenant <id>`; force a tool with `-AuthMode`. |
| `Authentication` passes but 0 subscriptions | Wrong tenant or no Reader role | Check `-TenantId`; ask for Reader on the management group or subscriptions. |
| `HTTP 401` mid-run | Token expired or revoked | The script refreshes tokens automatically. If it persists, sign in again and use `-ResumePath`. |
| `HTTP 403 AuthorizationFailed` or `HTTP 401 RBACAccessDenied` on cost calls | Missing Cost Management Reader or billing role. Cost Management reports RBAC denials as **401**, which is not a token problem. | Grant the role (see [Permissions](#permissions)), then `-ResumePath`. Denials are not retried; after the first one, the remaining jobs for that scope are skipped and reported in one warning. |
| `Summary scope … No Cost Management access` warning (often the tenant root group) | You can read your subscriptions but not the management group used for reconciliation and pricing breakdowns | Optional data only. Grant Cost Management Reader there, pass a management group you can read with `-SummaryScope`, or silence it with `-SkipScopeSummary`. |
| BySubscription / ByResourceGroup tab is empty (workbooks from before the fix) | Report filters overlapped the title row, so Excel would not draw the pivot | Fixed. Recreate older workbooks with `-RebuildFromPath <run folder>`. |
| The .xlsx can no longer be read by scripts after saving it in Excel | A sensitivity label with encryption was applied when it was saved | Expected under your organization's policy. Keep the generated original, or recreate it with `-RebuildFromPath`. |
| `Cost Details unavailable (HTTP 400) … Query API used` | Offer not supported by Cost Details (PAYG, MSDN, some CSP) | Expected; the Query fallback covers it. It is slower because of QPU limits. |
| Many `429` responses, slow progress | Tenant QPU or Consumption throttling (other tools share the quota) | Retries use exponential backoff plus jitter, never shorter than `Retry-After`. A 429 pauses other calls for the affected scope, or the API across the tenant when indicated by the throttle headers. For Cost Details, lower `-MaxConcurrentReports`, `-MaxReportsPerScope` and `-MaxCallsPerScopePerMinute`; for Query, lower `-QpuBudgetPercent`/`-MaxConcurrency`. Billing-scope Cost Details reduces the number of reports. |
| `Gave up after 9 attempts: HTTP 429` | The default 8 retries were exhausted | Wait for competing cost collectors to finish, then use `.\Get-AzureCostReport.ps1 -ResumePath '<run folder>' -MaxConcurrentReports 2 -MaxReportsPerScope 1 -MaxCallsPerScopePerMinute 2 -MaxRetries 12`. Completed data is kept; only missing/failed work is collected. Saved scope, location filters and time window are reused. Persistent throttling still marks the run Partial; these settings do not guarantee quota availability. |
| `The Cost Details API only serves the last 13 months` | Window too old | Reduce `-Months`/`-EndMonth`, or use `-Engine Query` (up to 37 months, slower). |
| Reports stay `InProgress` for a long time | Very large billing scope | Normal for big months. The script polls with `Retry-After`; resume later if interrupted. |
| Download fails with HTTP 403/404 | Report link expired | The script requests a new report automatically (up to 3 times). |
| `Resource Graph count drift` warning | Resources created or deleted during the scan | Informational; for exact counts run in a quiet window. |
| `Reconciliation` mismatches | Filters applied, data refreshed between calls, or missing detail | Check `Errors`. Small differences are usually refresh timing; resume or re-run otherwise. |
| `Preflight: Output folder` fails or low disk warning | No write access or too little free space | Use `-OutputPath` on a larger or writable volume. |
| Aggregation fails with `Cannot convert argument "val2"` / `System.Int32` in `Math.Max` | Older progress calculation overflows when total input exceeds 2,147,483,647 bytes | Update the script, then run `.\Get-AzureCostReport.ps1 -RebuildFromPath '<run folder>'` to aggregate existing downloads offline. If collection was incomplete, use `-ResumePath` instead. Keep the raw data; no re-download is needed for complete, valid files. |
| Out of memory or very slow Excel save | Huge RawData or PivotSource | Lower `-MaxExcelRawRows` / `-MaxPivotSourceRows`, or use `-SkipExcel`; rebuild later with `-RebuildFromPath`. |
| Workbook not found but CSVs exist | Excel step failed (for example the file is locked) | Close Excel and run `-RebuildFromPath`. A `.partial.xlsx` is never left as a final report. |
| Proxy or TLS errors (`HttpRequestException`) | Corporate proxy | The script uses the system proxy. Configure `HTTPS_PROXY` or the WinHTTP proxy. Never disable TLS validation. |
| `ImportExcel module` fails | Not installed or too old | `Install-Module ImportExcel -Scope CurrentUser -MinimumVersion 7.8.0`, or `-SkipExcel`. |
| `A different engine version is already loaded` | `CostReportEngine.cs` changed in an open session | Start a new PowerShell session. |
| Run interrupted (Ctrl+C, reboot) | – | `.\Get-AzureCostReport.ps1 -ResumePath <run folder>` |

---

## License

[MIT](LICENSE)
