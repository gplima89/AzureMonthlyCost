#Requires -Version 7.2
<#
.SYNOPSIS
    Collects Azure cost month by month (default: last 12 complete months, all visible subscriptions)
    and produces large CSV datasets plus an Excel cost-analysis workbook.

.DESCRIPTION
    Read-only. Designed for large estates (900+ subscriptions, 250K+ resources):
      * Cost Details engine (default for large scopes): asynchronous line-item reports per month,
        ideally at billing account / billing profile scope (one report per month for the whole estate),
        downloaded straight to disk. No customer storage account is required.
      * Query engine (small/filtered scopes): Cost Management Query API per subscription and month,
        governed by a tenant-wide query-processing-unit (QPU) limiter.
      * Azure Resource Graph inventory (SKU, tags, existence, orphan heuristics) and Advisor cost recommendations.
      * A compiled engine (CostReportEngine.cs) aggregates millions of rows in memory-efficient arrays.
    Supports checkpoint/resume (-ResumePath), offline report rebuild (-RebuildFromPath) and a
    prerequisite check (-CheckOnly). See README.md for details.

.EXAMPLE
    .\Get-AzureCostReport.ps1 -CheckOnly

.EXAMPLE
    .\Get-AzureCostReport.ps1 -CostDetailsScope '/providers/Microsoft.Billing/billingAccounts/12345678'

.EXAMPLE
    .\Get-AzureCostReport.ps1 -ManagementGroupId 'corp-prod' -ResourceType 'microsoft.compute/virtualmachines' -Tag @{ Environment = 'Prod' }

.EXAMPLE
    .\Get-AzureCostReport.ps1 -ResumePath .\AzureCostReport_20261130T193000Z
#>
[CmdletBinding()]
param(
    # ----- scope -----
    [ValidatePattern('^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$')]
    [string]$TenantId,
    [string[]]$ManagementGroupId,
    [ValidatePattern('^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$')]
    [string[]]$SubscriptionId,
    [ValidatePattern('^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$')]
    [string[]]$ExcludeSubscriptionId,
    [switch]$ExcludeDisabledSubscriptions,

    # ----- filters (wildcards * and ? are applied locally) -----
    [string[]]$ResourceGroupName,
    [string[]]$ResourceType,
    [string[]]$Location,
    [string[]]$MeterCategory,
    [string[]]$PricingModel,
    [string[]]$ChargeType,
    [string[]]$PublisherType,
    [hashtable]$Tag,

    # ----- time window -----
    [ValidateRange(1, 36)][int]$Months = 12,
    [ValidatePattern('^\d{4}-(0[1-9]|1[0-2])$')][string]$EndMonth,
    [switch]$IncludeCurrentMonth,
    [ValidateSet('AmortizedCost', 'ActualCost')][string]$CostType = 'AmortizedCost',

    # ----- collection engine -----
    [ValidateSet('Auto', 'CostDetails', 'Query')][string]$Engine = 'Auto',
    [string[]]$CostDetailsScope,
    [ValidateRange(1, 5000)][int]$QueryEngineMaxSubscriptions = 25,
    [switch]$NoQueryFallback,
    [ValidateSet('MeterCategory', 'ServiceName', 'ResourceLocation', 'PricingModel', 'ChargeType', 'PublisherType', 'None')]
    [string]$QuerySecondaryDimension = 'MeterCategory',
    [string[]]$SummaryScope,
    [switch]$SkipScopeSummary,
    [switch]$SkipInventory,
    [switch]$SkipAdvisor,

    # ----- analysis -----
    [string[]]$TagName = @('Environment', 'Owner', 'CostCenter', 'Application'),
    [ValidateRange(1, 36)][int]$ForecastMonths = 12,
    [ValidateRange(1, 100)][int]$TopN = 10,
    [ValidateSet('LastVsFirst', 'Avg3')][string]$RankingMethod = 'LastVsFirst',
    [ValidateRange(0, 100000)][double]$AnomalyPercent = 25,
    [ValidateRange(0, 1000000000)][double]$AnomalyMinAmount = 100,

    # ----- output -----
    [string]$OutputPath,
    [string]$ResumePath,
    [string]$RebuildFromPath,
    [switch]$SkipExcel,
    [ValidateRange(1000, 10000000)][int]$MaxExcelRawRows = 300000,
    [ValidateRange(1000, 1048575)][int]$MaxPivotSourceRows = 500000,

    # ----- execution -----
    [ValidateSet('Auto', 'AzPowerShell', 'AzCli')][string]$AuthMode = 'Auto',
    [string]$ResourceManagerUrl = 'https://management.azure.com',
    [ValidateRange(1, 64)][int]$MaxConcurrency = 8,
    [ValidateRange(1, 200)][int]$MaxConcurrentReports = 12,
    [ValidateRange(1, 20)][int]$MaxReportsPerScope = 2,
    [ValidateRange(1, 32)][int]$MaxConcurrentDownloads = 4,
    [ValidateRange(10, 100)][int]$QpuBudgetPercent = 80,
    [ValidateRange(1, 60)][int]$MaxCallsPerScopePerMinute = 4,
    [ValidateRange(0, 20)][int]$MaxRetries = 8,
    [ValidateRange(10, 1000)][int]$ArgSubscriptionBatchSize = 200,
    [ValidateRange(30, 7200)][int]$RequestTimeoutSeconds = 300,
    [switch]$CheckOnly
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'Continue'

$script:ScriptVersion = '1.1.0'
$script:ApiQuery = '2023-11-01'
$script:ApiCostDetails = '2025-03-01'
$script:ApiArg = '2022-10-01'
$script:ApiBilling = '2024-04-01'
$script:ArmUrl = $ResourceManagerUrl.TrimEnd('/')
$script:LogFile = $null
$script:RunErrors = [System.Collections.Generic.List[object]]::new()
$script:Notes = [System.Collections.Generic.List[string]]::new()
$script:Token = $null
$script:TokenExpiry = [datetime]::MinValue
$script:Auth = $null
$script:QueryAggName = 'Cost'
$script:QueryUseTop = $true
$script:PauseUntil = @{ Query = [datetime]::MinValue; CostDetails = [datetime]::MinValue }
$script:ScopePauseUntil = @{}
$script:DeniedScopes = @{}
$script:SummaryAccess = @{}
$script:QpuLog = [System.Collections.Generic.Queue[object]]::new()
$script:ScopeCalls = @{}
$script:Stats = [ordered]@{ ApiCalls = 0; Throttled = 0; Retries = 0; QpuUsed = 0.0; BytesDownloaded = [long]0; Fallbacks = 0 }
$script:Utf8NoBom = [System.Text.UTF8Encoding]::new($false)
$script:RunState = $null
$script:RunDir = $null
$script:Cfg = $null
$script:Jobs = $null
$script:AllSubscriptions = @()
$script:SelectedSubscriptions = @()
$script:AzCliPath = 'az'
$script:EngineVersionLoaded = $null
$script:Mode = 'New'

#region ---------- logging & helpers ----------
function Write-Log {
    param([Parameter(Mandatory)][string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR', 'DEBUG')][string]$Level = 'INFO')
    $line = '{0:yyyy-MM-ddTHH:mm:ssZ} [{1}] {2}' -f [datetime]::UtcNow, $Level, $Message
    if ($script:LogFile) {
        try { [System.IO.File]::AppendAllText($script:LogFile, $line + [Environment]::NewLine) } catch { Write-Verbose "Log write failed: $($_.Exception.Message)" }
    }
    switch ($Level) {
        'WARN' { Write-Warning $Message }
        'ERROR' { Write-Host $line -ForegroundColor Red }
        'DEBUG' { Write-Verbose $line }
        default { Write-Host $line }
    }
}

function Add-RunError {
    param([string]$Stage, [string]$Scope, [string]$Month = '', [int]$HttpStatus = 0, [string]$Message, [switch]$Warning)
    $script:RunErrors.Add([pscustomobject]@{
            TimeUtc = [datetime]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ssZ'); Severity = $(if ($Warning) { 'Warning' } else { 'Error' })
            Stage = $Stage; Scope = $Scope; Month = $Month; HttpStatus = $HttpStatus; Message = $Message
        })
    Write-Log -Level $(if ($Warning) { 'WARN' } else { 'ERROR' }) -Message "$Stage [$Scope $Month] $Message"
}

function Get-PropValue {
    param($Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] } else { return $Default } }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { return $p.Value }
    return $Default
}

function ConvertTo-SafeName {
    param([string]$Value)
    $s = ($Value -replace '[^A-Za-z0-9\-_.]', '_').Trim('_')
    if ($s.Length -gt 80) {
        $hash = [System.BitConverter]::ToString([System.Security.Cryptography.SHA256]::HashData([System.Text.Encoding]::UTF8.GetBytes($Value))).Replace('-', '').Substring(0, 12)
        $s = $s.Substring(0, 60) + '_' + $hash
    }
    return $s
}

function Save-JsonFile {
    param($Object, [string]$Path)
    $tmp = "$Path.tmp"
    [System.IO.File]::WriteAllText($tmp, ($Object | ConvertTo-Json -Depth 20), $script:Utf8NoBom)
    Move-Item -LiteralPath $tmp -Destination $Path -Force
}

function Get-RetryDelaySeconds {
    param([AzCostReport.HttpResult]$Result, [int]$Attempt)
    $ra = $Result.GetRetryAfterSeconds()
    $backoff = [math]::Min(300, 5 * [math]::Pow(2, [math]::Max(0, $Attempt - 1)))
    $base = [math]::Max($ra, $backoff)
    return [int][math]::Ceiling($base + (Get-Random -Minimum 0.0 -Maximum 3.0))
}

function Test-RetryableStatus { param([int]$Status) return $Status -in 0, 408, 409, 429, 500, 502, 503, 504 }

# Authorization (RBAC) denials are final. Cost Management reports them as HTTP 401 'RBACAccessDenied',
# which must not be confused with an expired token (also 401).
function Test-PermissionDenied {
    param([AzCostReport.HttpResult]$Result)
    if ($Result.Status -eq 403) { return $true }
    return $Result.Status -eq 401 -and $Result.ShortBody(2000) -match 'RBACAccessDenied|AuthorizationFailed|does not have authorization|LinkedAuthorizationFailed'
}
#endregion

#region ---------- engine ----------
function Import-CostEngine {
    $enginePath = Join-Path $PSScriptRoot 'CostReportEngine.cs'
    if (-not (Test-Path -LiteralPath $enginePath)) { throw "Companion file not found: $enginePath. Keep CostReportEngine.cs next to the script." }
    $version = (Get-FileHash -LiteralPath $enginePath -Algorithm SHA256).Hash.Substring(0, 12)
    if ('AzCostReport.CostEngine' -as [type]) {
        if ($script:EngineVersionLoaded -and $script:EngineVersionLoaded -ne $version) {
            Write-Log -Level WARN 'A different engine version is already loaded in this PowerShell session; start a new session to load the updated CostReportEngine.cs.'
        }
        return
    }
    Add-Type -TypeDefinition (Get-Content -LiteralPath $enginePath -Raw) -Language CSharp -IgnoreWarnings
    $script:EngineVersionLoaded = $version
}
#endregion

#region ---------- authentication ----------
function Invoke-AzCli {
    param([Parameter(Mandatory)][string[]]$Arguments)
    $errFile = [System.IO.Path]::GetTempFileName()
    try {
        $out = & $script:AzCliPath @Arguments 2> $errFile
        $code = $LASTEXITCODE
        if ($code -ne 0) {
            $err = (Get-Content -LiteralPath $errFile -Raw -ErrorAction SilentlyContinue)
            throw "Azure CLI 'az $($Arguments[0]) $($Arguments[1])' failed (exit $code): $err"
        }
        return ($out -join "`n")
    }
    finally { Remove-Item -LiteralPath $errFile -Force -ErrorAction SilentlyContinue }
}

function Initialize-Auth {
    $result = [ordered]@{ Mode = $null; TenantId = $null; Account = $null; Detail = '' }
    $tryPs = $AuthMode -in 'Auto', 'AzPowerShell'
    $tryCli = $AuthMode -in 'Auto', 'AzCli'
    $details = @()
    if ($tryPs) {
        if (Get-Module -ListAvailable -Name Az.Accounts) {
            Import-Module Az.Accounts -ErrorAction Stop -WarningAction SilentlyContinue
            $ctx = Get-AzContext -ErrorAction SilentlyContinue
            if ($ctx -and $ctx.Account) {
                $result.Mode = 'AzPowerShell'; $result.TenantId = [string]$ctx.Tenant.Id; $result.Account = [string]$ctx.Account.Id
            }
            else { $details += 'Az.Accounts is installed but no context is signed in (run Connect-AzAccount).' }
        }
        else { $details += 'Az.Accounts module not found.' }
    }
    if (-not $result.Mode -and $tryCli) {
        $cmd = Get-Command az -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($cmd) {
            $script:AzCliPath = $cmd.Source
            try {
                $acct = Invoke-AzCli @('account', 'show', '--output', 'json') | ConvertFrom-Json
                $result.Mode = 'AzCli'; $result.TenantId = [string]$acct.tenantId; $result.Account = [string]$acct.user.name
            }
            catch { $details += "Azure CLI found but not signed in (run az login): $($_.Exception.Message.Split("`n")[0])" }
        }
        else { $details += 'Azure CLI (az) not found on PATH.' }
    }
    if (-not $result.Mode) { throw "No usable Azure authentication context. $($details -join ' ')" }
    if ($TenantId -and $result.TenantId -and $result.TenantId -ne $TenantId) {
        $result.Detail = "Signed-in default tenant is $($result.TenantId); tokens will be requested for tenant $TenantId."
    }
    if ($TenantId) { $result.TenantId = $TenantId }
    $script:Auth = [pscustomobject]$result
    return $script:Auth
}

function Get-ArmToken {
    param([switch]$Force)
    if (-not $Force -and $script:Token -and $script:TokenExpiry -gt [datetime]::UtcNow.AddMinutes(5)) { return $script:Token }
    if (-not $script:Auth) { $null = Initialize-Auth }
    $resource = $script:ArmUrl + '/'
    if ($script:Auth.Mode -eq 'AzPowerShell') {
        $p = @{ ResourceUrl = $resource; ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
        if ($script:Auth.TenantId) { $p.TenantId = $script:Auth.TenantId }
        $t = Get-AzAccessToken @p
        $script:Token = if ($t.Token -is [securestring]) { [System.Net.NetworkCredential]::new('', $t.Token).Password } else { [string]$t.Token }
        $script:TokenExpiry = $t.ExpiresOn.UtcDateTime
    }
    else {
        $a = @('account', 'get-access-token', '--resource', $resource, '--output', 'json')
        if ($script:Auth.TenantId) { $a += @('--tenant', $script:Auth.TenantId) }
        $o = Invoke-AzCli $a | ConvertFrom-Json
        $script:Token = [string]$o.accessToken
        $epoch = Get-PropValue $o 'expires_on'
        $script:TokenExpiry = if ($epoch) { [DateTimeOffset]::FromUnixTimeSeconds([long]$epoch).UtcDateTime } else { ([datetime]$o.expiresOn).ToUniversalTime() }
    }
    if ([string]::IsNullOrWhiteSpace($script:Token)) { throw 'Token acquisition returned an empty token.' }
    return $script:Token
}
#endregion

#region ---------- ARM / Resource Graph ----------
function Invoke-ArmRequest {
    param(
        [Parameter(Mandatory)][ValidateSet('GET', 'POST', 'PUT')][string]$Method,
        [Parameter(Mandatory)][string]$Url,
        $Body,
        [string]$Stage = 'ARM request',
        [int]$MaxAttempts = ($MaxRetries + 1),
        [switch]$AllowFailure
    )
    $json = if ($null -eq $Body) { $null } elseif ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 30 -Compress }
    $full = if ($Url -match '^https?://') { $Url } else { $script:ArmUrl + $Url }
    $authRetried = $false
    for ($attempt = 1; ; $attempt++) {
        $r = [AzCostReport.Http]::Send($Method, $full, (Get-ArmToken), $json, $RequestTimeoutSeconds)
        $script:Stats.ApiCalls++
        if ($r.Status -ge 200 -and $r.Status -lt 300) { return $r }
        if ($r.Status -eq 401 -and -not $authRetried -and -not (Test-PermissionDenied $r)) { $authRetried = $true; $null = Get-ArmToken -Force; $attempt--; continue }
        if (-not (Test-RetryableStatus $r.Status) -or $attempt -ge $MaxAttempts) {
            if ($AllowFailure) { return $r }
            throw "$Stage failed: HTTP $($r.Status) $($r.ShortBody(800))"
        }
        if ($r.Status -eq 429) { $script:Stats.Throttled++ }
        $script:Stats.Retries++
        $wait = Get-RetryDelaySeconds $r $attempt
        Write-Log -Level DEBUG "$Stage transient HTTP $($r.Status); retry $attempt in ${wait}s"
        Start-Sleep -Seconds $wait
    }
}

function New-ArgBody {
    param([string]$Query, [string[]]$Subscriptions, [string[]]$ManagementGroups, [string]$SkipToken)
    $opts = [ordered]@{ '$top' = 1000; resultFormat = 'objectArray' }
    if ($SkipToken) { $opts['$skipToken'] = $SkipToken }
    $b = [ordered]@{ query = $Query; options = $opts }
    if ($Subscriptions) { $b.subscriptions = @($Subscriptions) }
    if ($ManagementGroups) { $b.managementGroups = @($ManagementGroups) }
    return $b
}

# Small result sets (subscriptions, advisor, counts) returned as objects; full skip-token paging.
function Invoke-ArgQuery {
    param([Parameter(Mandatory)][string]$Query, [string[]]$Subscriptions, [string[]]$ManagementGroups, [string]$Stage = 'Resource Graph query')
    $rows = [System.Collections.Generic.List[object]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    $token = $null
    do {
        $r = Invoke-ArmRequest -Method POST -Url "/providers/Microsoft.ResourceGraph/resources?api-version=$($script:ApiArg)" -Body (New-ArgBody $Query $Subscriptions $ManagementGroups $token) -Stage $Stage
        $o = $r.Body | ConvertFrom-Json -Depth 64
        $data = @(Get-PropValue $o 'data' @())
        foreach ($d in $data) { $rows.Add($d) }
        $next = Get-PropValue $o '$skipToken'
        $trunc = [string](Get-PropValue $o 'resultTruncated' 'false')
        if ($next) {
            if (-not $seen.Add($next)) { throw "$Stage returned a repeated skip token; aborting to avoid duplicate pages." }
            if ($data.Count -eq 0) { throw "$Stage returned an empty page with a continuation token." }
        }
        elseif ($trunc -eq 'true' -or $trunc -eq 'True') { throw "$Stage result was truncated without a continuation token." }
        $token = $next
    } while ($token)
    return $rows.ToArray()
}

$script:InventoryKql = @'
resources
| project id = tolower(id), name, type = tolower(type), location, resourceGroup = tolower(resourceGroup), subscriptionId = tolower(subscriptionId), kind,
    skuName = tostring(sku.name), skuTier = tostring(sku.tier), skuCapacity = tostring(sku.capacity),
    vmSize = tostring(properties.hardwareProfile.vmSize), propSku = tostring(properties.sku.name),
    powerState = tostring(properties.extended.instanceView.powerState.code), tags,
    orphanReason = case(
        type =~ 'microsoft.compute/disks' and tostring(properties.diskState) =~ 'Unattached', 'Unattached managed disk',
        type =~ 'microsoft.network/publicipaddresses' and isnull(properties.ipConfiguration) and isnull(properties.natGateway), 'Unassociated public IP address',
        type =~ 'microsoft.web/serverfarms' and toint(properties.numberOfSites) == 0, 'App Service plan without apps',
        type =~ 'microsoft.compute/virtualmachines' and tostring(properties.extended.instanceView.powerState.code) =~ 'PowerState/stopped', 'VM stopped but not deallocated (compute still billed)',
        type =~ 'microsoft.compute/virtualmachines' and tostring(properties.extended.instanceView.powerState.code) =~ 'PowerState/deallocated', 'VM deallocated (disks and IPs still billed)',
        type =~ 'microsoft.network/loadbalancers' and tostring(sku.name) =~ 'Standard' and array_length(properties.backendAddressPools) == 0, 'Standard load balancer without backend pools',
        type =~ 'microsoft.network/natgateways' and isnull(properties.subnets), 'NAT gateway not attached to subnets',
        type =~ 'microsoft.compute/snapshots' and todatetime(properties.timeCreated) < ago(90d), 'Snapshot older than 90 days',
        type =~ 'microsoft.network/applicationgateways' and array_length(properties.backendAddressPools) == 0, 'Application gateway without backend pools',
        '')
| order by id asc
'@

$script:AdvisorKql = @'
advisorresources
| where type =~ 'microsoft.advisor/recommendations' and tostring(properties.category) =~ 'Cost'
| project id = tolower(id), subscriptionId = tolower(subscriptionId),
    resourceId = tolower(tostring(properties.resourceMetadata.resourceId)),
    impactedField = tostring(properties.impactedField), impactedValue = tostring(properties.impactedValue),
    impact = tostring(properties.impact), problem = tostring(properties.shortDescription.problem),
    solution = tostring(properties.shortDescription.solution),
    annualSavings = todouble(properties.extendedProperties.annualSavingsAmount),
    savingsAmount = todouble(properties.extendedProperties.savingsAmount),
    savingsCurrency = tostring(properties.extendedProperties.savingsCurrency),
    term = tostring(properties.extendedProperties.term), lookbackPeriod = tostring(properties.extendedProperties.lookbackPeriod),
    lastUpdated = tostring(properties.lastUpdated)
| order by id asc
'@

# Streams the full resource inventory (skip-token paging per subscription batch) into the engine and a CSV.
function Invoke-InventoryCollection {
    param([Parameter(Mandatory)]$CostEngine, [Parameter(Mandatory)][string[]]$SubscriptionIds, [Parameter(Mandatory)][string]$OutFile)
    $tmp = "$OutFile.tmp"
    $writer = [System.IO.StreamWriter]::new($tmp, $false, $script:Utf8NoBom, 1MB)
    $totalExpected = 0; $totalRows = 0; $totalDup = 0; $pages = 0
    try {
        $writer.WriteLine([AzCostReport.CostEngine]::InventoryHeader([string[]]$CostEngine.TagNames))
        $batches = [math]::Ceiling($SubscriptionIds.Count / $ArgSubscriptionBatchSize)
        for ($b = 0; $b -lt $batches; $b++) {
            $batch = @($SubscriptionIds | Select-Object -Skip ($b * $ArgSubscriptionBatchSize) -First $ArgSubscriptionBatchSize)
            $countRow = @(Invoke-ArgQuery -Query 'resources | count' -Subscriptions $batch -Stage 'Inventory count')
            $expected = if ($countRow.Count -gt 0) { [long](Get-PropValue $countRow[0] 'Count' 0) } else { 0 }
            $totalExpected += $expected
            $token = $null; $seen = [System.Collections.Generic.HashSet[string]]::new(); $batchRows = 0; $batchDup = 0
            do {
                $r = Invoke-ArmRequest -Method POST -Url "/providers/Microsoft.ResourceGraph/resources?api-version=$($script:ApiArg)" -Body (New-ArgBody $script:InventoryKql $batch $null $token) -Stage 'Inventory page'
                $page = $CostEngine.IngestInventoryPage($r.Body, $writer)
                $pages++; $batchRows += $page.Count; $batchDup += $page.Duplicates
                if ($page.SkipToken) {
                    if (-not $seen.Add($page.SkipToken)) { throw 'Resource Graph returned a repeated skip token during inventory paging.' }
                    if ($page.Count -eq 0) { throw 'Resource Graph returned an empty inventory page with a continuation token.' }
                }
                elseif ($page.Truncated) { throw 'Resource Graph inventory result was truncated without a continuation token.' }
                $token = $page.SkipToken
                Write-Progress -Id 2 -Activity 'Resource inventory (Azure Resource Graph)' -Status "Batch $($b + 1)/$batches - $($totalRows + $batchRows) rows, $pages pages" -PercentComplete ([math]::Min(100, 100 * ($b + 1) / $batches))
            } while ($token)
            $totalRows += $batchRows; $totalDup += $batchDup
            if ($batchRows -ne $expected) {
                Add-RunError -Warning -Stage 'Inventory' -Scope "batch $($b + 1)" -Message "Resource Graph count drift: count query returned $expected, pages returned $batchRows (ARG is eventually consistent; collect in a stable window if exact counts matter)."
            }
            if ($batchDup -gt 0) { Add-RunError -Warning -Stage 'Inventory' -Scope "batch $($b + 1)" -Message "$batchDup duplicate resource IDs were ignored." }
        }
    }
    finally { $writer.Dispose(); Write-Progress -Id 2 -Activity 'Resource inventory' -Completed }
    Move-Item -LiteralPath $tmp -Destination $OutFile -Force
    $info = [ordered]@{ ExpectedCount = $totalExpected; RowsReturned = $totalRows; Duplicates = $totalDup; Unique = $CostEngine.InventoryCount; Pages = $pages; CompletedUtc = [datetime]::UtcNow.ToString('o') }
    Save-JsonFile $info "$OutFile.done"
    Write-Log "Inventory: $($CostEngine.InventoryCount) unique resources ($pages pages, count query $totalExpected)."
    return [pscustomobject]$info
}

function Invoke-AdvisorCollection {
    param([Parameter(Mandatory)][string[]]$SubscriptionIds, [Parameter(Mandatory)][string]$OutFile)
    $all = [System.Collections.Generic.List[object]]::new()
    $batches = [math]::Ceiling($SubscriptionIds.Count / $ArgSubscriptionBatchSize)
    for ($b = 0; $b -lt $batches; $b++) {
        $batch = @($SubscriptionIds | Select-Object -Skip ($b * $ArgSubscriptionBatchSize) -First $ArgSubscriptionBatchSize)
        foreach ($row in (Invoke-ArgQuery -Query $script:AdvisorKql -Subscriptions $batch -Stage 'Advisor recommendations')) { $all.Add($row) }
    }
    $all | Select-Object id, subscriptionId, resourceId, impactedField, impactedValue, impact, problem, solution, annualSavings, savingsAmount, savingsCurrency, term, lookbackPeriod, lastUpdated |
        Export-Csv -LiteralPath $OutFile -NoTypeInformation -Encoding utf8
    Write-Log "Advisor: $($all.Count) cost recommendations."
    return $all.Count
}
#endregion

#region ---------- time window, scope & configuration ----------
function Get-MonthWindow {
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $now = [datetime]::UtcNow
    $cur = [datetime]::new($now.Year, $now.Month, 1, 0, 0, 0, [DateTimeKind]::Utc)
    $end = if ($EndMonth) { [datetime]::ParseExact("$EndMonth-01", 'yyyy-MM-dd', $inv, [System.Globalization.DateTimeStyles]'AssumeUniversal,AdjustToUniversal') } else { $cur.AddMonths(-1) }
    if ($end -gt $cur) { throw "EndMonth $EndMonth is in the future." }
    $includeCurrent = $IncludeCurrentMonth.IsPresent -or ($end -eq $cur)
    $completeEnd = if ($end -eq $cur) { $cur.AddMonths(-1) } else { $end }
    if ($includeCurrent -and $completeEnd -ne $cur.AddMonths(-1)) { throw '-IncludeCurrentMonth can only be combined with an -EndMonth equal to the previous or current month.' }
    $start = $completeEnd.AddMonths( - ($Months - 1))
    $defs = [System.Collections.Generic.List[object]]::new()
    for ($d = $start; $d -le $completeEnd; $d = $d.AddMonths(1)) {
        $defs.Add([ordered]@{ Label = $d.ToString('yyyy-MM', $inv); Start = $d.ToString('yyyy-MM-dd', $inv); End = $d.AddMonths(1).AddDays(-1).ToString('yyyy-MM-dd', $inv); Complete = $true })
    }
    if ($includeCurrent) {
        $defs.Add([ordered]@{ Label = $cur.ToString('yyyy-MM', $inv); Start = $cur.ToString('yyyy-MM-dd', $inv); End = $now.Date.ToString('yyyy-MM-dd', $inv); Complete = $false })
    }
    return , $defs.ToArray()
}

function Get-VisibleSubscriptions {
    $kql = @'
resourcecontainers
| where type =~ 'microsoft.resources/subscriptions'
| project subscriptionId = tolower(subscriptionId), name, state = tostring(properties.state),
    quotaId = tostring(properties.subscriptionPolicies.quotaId), mgChain = properties.managementGroupAncestorsChain
| order by subscriptionId asc
'@
    $rows = Invoke-ArgQuery -Query $kql -ManagementGroups $ManagementGroupId -Stage 'Subscription discovery'
    foreach ($row in $rows) {
        $chain = @(@(Get-PropValue $row 'mgChain' @()) | Where-Object { $null -ne $_ })
        $names = @($chain | ForEach-Object { $dn = Get-PropValue $_ 'displayName'; if ($dn) { $dn } else { Get-PropValue $_ 'name' } })
        [array]::Reverse($names)
        [pscustomobject]@{
            SubscriptionId      = [string]$row.subscriptionId
            SubscriptionName    = [string](Get-PropValue $row 'name' '')
            State               = [string](Get-PropValue $row 'state' '')
            OfferQuotaId        = [string](Get-PropValue $row 'quotaId' '')
            ManagementGroup     = $(if ($names.Count -gt 0) { [string]$names[-1] } else { '' })
            ManagementGroupPath = ($names -join ' > ')
            Selected            = $false
            Source              = 'ResourceGraph'
        }
    }
}

function Select-TargetSubscriptions {
    param([object[]]$Visible)
    $byId = @{}
    foreach ($s in $Visible) { $byId[$s.SubscriptionId.ToLowerInvariant()] = $s }
    $selected = [System.Collections.Generic.List[object]]::new()
    $missing = @()
    if ($SubscriptionId) {
        foreach ($id in ($SubscriptionId | ForEach-Object { $_.ToLowerInvariant() } | Select-Object -Unique)) {
            if ($byId.ContainsKey($id)) { $selected.Add($byId[$id]) }
            else {
                $missing += $id
                $selected.Add([pscustomobject]@{ SubscriptionId = $id; SubscriptionName = ''; State = 'Unknown'; OfferQuotaId = ''; ManagementGroup = ''; ManagementGroupPath = ''; Selected = $false; Source = 'Parameter (not visible in Resource Graph)' })
            }
        }
    }
    else { foreach ($s in $Visible) { $selected.Add($s) } }
    $excluded = @($ExcludeSubscriptionId | Where-Object { $_ } | ForEach-Object { $_.ToLowerInvariant() })
    $final = @($selected | Where-Object { $_.SubscriptionId -notin $excluded })
    if ($ExcludeDisabledSubscriptions) { $final = @($final | Where-Object { $_.State -notin 'Disabled', 'Deleted' }) }
    foreach ($s in $final) { $s.Selected = $true }
    return [pscustomobject]@{ Selected = $final; Missing = $missing }
}

function Get-FilterSet {
    [ordered]@{
        ResourceGroup = @($ResourceGroupName | Where-Object { $_ }); ResourceType = @($ResourceType | Where-Object { $_ }); Location = @($Location | Where-Object { $_ })
        Service = @($MeterCategory | Where-Object { $_ }); PricingModel = @($PricingModel | Where-Object { $_ }); ChargeType = @($ChargeType | Where-Object { $_ }); PublisherType = @($PublisherType | Where-Object { $_ })
    }
}

function Get-TagFilterSet {
    $t = [ordered]@{}
    if ($Tag) { foreach ($k in $Tag.Keys) { $t[[string]$k] = @($Tag[$k] | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_ }) } }
    return $t
}

# Server-side Cost Management filter. Wildcards and location are applied locally only.
function Get-QueryFilter {
    $exprs = [System.Collections.Generic.List[object]]::new()
    $map = [ordered]@{ ResourceGroup = 'ResourceGroupName'; ResourceType = 'ResourceType'; Service = 'MeterCategory'; PricingModel = 'PricingModel'; ChargeType = 'ChargeType'; PublisherType = 'PublisherType' }
    foreach ($k in $map.Keys) {
        $vals = @($script:Cfg.Filters[$k])
        if ($vals.Count -eq 0 -or ($vals | Where-Object { $_ -match '[*?]' })) { continue }
        $all = @(@($vals) + @($vals | ForEach-Object { $_.ToLowerInvariant() }) | Select-Object -Unique)
        $exprs.Add(@{ dimensions = [ordered]@{ name = $map[$k]; operator = 'In'; values = $all } })
    }
    foreach ($k in $script:Cfg.Tag.Keys) {
        $vals = @($script:Cfg.Tag[$k])
        if ($vals.Count -eq 0 -or ($vals | Where-Object { $_ -match '[*?]' })) { continue }
        $exprs.Add(@{ tags = [ordered]@{ name = $k; operator = 'In'; values = $vals } })
    }
    if ($exprs.Count -eq 0) { return $null }
    if ($exprs.Count -eq 1) { return $exprs[0] }
    return @{ and = $exprs.ToArray() }
}

function New-QueryBody {
    param([string]$From, [string]$To, [string[]]$GroupBy, $Filter)
    $ds = [ordered]@{ granularity = 'Monthly'; aggregation = @{ totalCost = [ordered]@{ name = $script:QueryAggName; function = 'Sum' } } }
    if ($GroupBy) { $ds.grouping = @($GroupBy | ForEach-Object { [ordered]@{ type = 'Dimension'; name = $_ } }) }
    if ($Filter) { $ds.filter = $Filter }
    $body = [ordered]@{ type = $script:Cfg.CostType; timeframe = 'Custom'; timePeriod = [ordered]@{ from = "$($From)T00:00:00Z"; to = "$($To)T23:59:59Z" }; dataset = $ds }
    return ($body | ConvertTo-Json -Depth 30 -Compress)
}

function Get-QueryUrl {
    param([string]$Scope)
    $u = "$($script:ArmUrl)$Scope/providers/Microsoft.CostManagement/query?api-version=$($script:ApiQuery)"
    if ($script:QueryUseTop) { $u += '&$top=5000' }
    return $u
}

function Test-BillingScope { param([string]$Scope) return $Scope -match '^/providers/Microsoft\.Billing/' }

# Canonicalizes -CostDetailsScope values; rejects duplicates and nested scopes that would double count.
function Resolve-CostDetailsScopes {
    param([string[]]$Scopes)
    $clean = [System.Collections.Generic.List[string]]::new()
    foreach ($s in @($Scopes | Where-Object { $_ })) {
        $c = '/' + $s.Trim().Trim('/')
        if (-not (Test-BillingScope $c) -and $c -notmatch '^/subscriptions/[0-9a-fA-F-]{36}$') {
            throw "Unsupported -CostDetailsScope '$s'. Use a billing scope (/providers/Microsoft.Billing/billingAccounts/...) or /subscriptions/<id>."
        }
        if (-not ($clean | Where-Object { $_ -ieq $c })) { $clean.Add($c) }
    }
    foreach ($a in $clean) {
        foreach ($b in $clean) {
            if ($a -ne $b -and $b.StartsWith($a + '/', [System.StringComparison]::OrdinalIgnoreCase)) { throw "-CostDetailsScope '$b' is inside '$a'; collecting both would double count. Pass only one of them." }
        }
    }
    return , $clean.ToArray()
}

# Query API rows carry ResourceId plus ONE secondary dimension and no tags. Decide which filters can be honoured.
function Resolve-QueryFilterPlan {
    param($Filters, $Tags, [string]$Secondary)
    $isWild = { param($v) @($v | Where-Object { $_ -match '[*?]' }).Count -gt 0 }
    $needs = [System.Collections.Generic.List[string]]::new()
    if (@($Filters['Location']).Count -gt 0) { $needs.Add('ResourceLocation') }
    if (& $isWild $Filters['Service']) { $needs.Add('MeterCategory') }
    foreach ($d in 'PricingModel', 'ChargeType', 'PublisherType') { if (& $isWild $Filters[$d]) { $needs.Add($d) } }
    $tagWild = @($Tags.Keys | Where-Object { & $isWild $Tags[$_] })
    $localOnly = $needs.Count -gt 0 -or $tagWild.Count -gt 0 -or (& $isWild $Filters['ResourceGroup']) -or (& $isWild $Filters['ResourceType'])
    $problems = [System.Collections.Generic.List[string]]::new()
    $sec = $Secondary
    if ($needs.Count -eq 1) {
        $need = $needs[0]
        $satisfied = $sec -eq $need -or ($need -eq 'MeterCategory' -and $sec -eq 'ServiceName')
        if (-not $satisfied) { $sec = $need; $script:Notes.Add("Query API secondary dimension set to $need so the requested filter can be applied to Query data.") }
    }
    elseif ($needs.Count -gt 1) { $problems.Add("Query API data carries only one extra dimension, but these filters need several: $($needs -join ', ')") }
    if ($tagWild.Count -gt 0) { $problems.Add("wildcard tag filters ($($tagWild -join ', ')) cannot be applied to Query API data, which has no tags column; use exact tag values") }
    return [pscustomobject]@{ Secondary = $sec; LocalOnly = $localOnly; Problems = $problems.ToArray() }
}
#endregion

#region ---------- preflight ----------
function Invoke-Preflight {
    param([switch]$Offline)
    $checks = [System.Collections.Generic.List[object]]::new()
    $add = { param($Name, $Status, $Detail, $Fix) $checks.Add([pscustomobject]@{ Check = $Name; Status = $Status; Detail = $Detail; Remediation = $Fix }) }
    $ctx = [ordered]@{ Checks = $checks; Visible = @(); Selection = $null; Failed = $false }

    $is64 = [Environment]::Is64BitProcess
    & $add 'PowerShell runtime' $(if ($is64) { 'Pass' } else { 'Warn' }) "PowerShell $($PSVersionTable.PSVersion) ($(if ($is64) { '64-bit' } else { '32-bit' }))" $(if ($is64) { '' } else { 'Use 64-bit PowerShell 7 for large estates.' })
    try { Import-CostEngine; & $add 'Compiled engine' 'Pass' 'CostReportEngine.cs compiled/loaded.' '' }
    catch { & $add 'Compiled engine' 'Fail' $_.Exception.Message 'Keep CostReportEngine.cs next to the script and run in PowerShell 7.2+.' }

    if (-not $SkipExcel) {
        $ie = Get-Module -ListAvailable -Name ImportExcel | Sort-Object Version -Descending | Select-Object -First 1
        if ($ie -and $ie.Version -ge [version]'7.8.0') { & $add 'ImportExcel module' 'Pass' "ImportExcel $($ie.Version)" '' }
        else { & $add 'ImportExcel module' 'Fail' $(if ($ie) { "ImportExcel $($ie.Version) is older than 7.8.0" } else { 'Not installed' }) 'Install-Module ImportExcel -Scope CurrentUser -MinimumVersion 7.8.0   (or run with -SkipExcel for CSV-only output)' }
    }

    $base = if ($RebuildFromPath) { $RebuildFromPath } elseif ($ResumePath) { $ResumePath } elseif ($OutputPath) { $OutputPath } else { $PWD.Path }
    try {
        $probeDir = $base
        while ($probeDir -and -not (Test-Path -LiteralPath $probeDir)) { $probeDir = Split-Path -Parent $probeDir }
        if (-not $probeDir) { throw "No existing parent folder for $base" }
        $probe = Join-Path $probeDir (".azcostreport_probe_{0}.tmp" -f [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText($probe, 'probe'); Remove-Item -LiteralPath $probe -Force
        $drive = [System.IO.DriveInfo]::new([System.IO.Path]::GetPathRoot((Resolve-Path -LiteralPath $probeDir).Path))
        $freeGb = [math]::Round($drive.AvailableFreeSpace / 1GB, 1)
        & $add 'Output folder' $(if ($freeGb -lt 20) { 'Warn' } else { 'Pass' }) "Writable: $probeDir (free space $freeGb GB; a probe file was created and removed)" $(if ($freeGb -lt 20) { 'Cost Details downloads for large estates can need tens of GB; free disk space or use -OutputPath on a larger volume.' } else { '' })
    }
    catch { & $add 'Output folder' 'Fail' $_.Exception.Message 'Choose a writable -OutputPath.' }

    $memGb = [math]::Round([GC]::GetGCMemoryInfo().TotalAvailableMemoryBytes / 1GB, 1)
    & $add 'Memory' $(if ($memGb -lt 16) { 'Warn' } else { 'Pass' }) "$memGb GB available to the process" $(if ($memGb -lt 16) { 'For 250K+ resources use a machine with 16 GB+ RAM, or reduce -MaxExcelRawRows / use -SkipExcel.' } else { '' })

    if ($Offline) { $ctx.Failed = @($checks | Where-Object Status -EQ 'Fail').Count -gt 0; return [pscustomobject]$ctx }

    try {
        $a = Initialize-Auth
        $null = Get-ArmToken -Force
        & $add 'Authentication' 'Pass' "$($a.Mode) as $($a.Account), tenant $($a.TenantId). $($a.Detail)" ''
    }
    catch {
        & $add 'Authentication' 'Fail' $_.Exception.Message 'Run Connect-AzAccount -Tenant <id> (Az PowerShell) or az login --tenant <id> (Azure CLI), then retry. Use -AuthMode to force one tool.'
        $ctx.Failed = $true
        return [pscustomobject]$ctx
    }

    try {
        $ctx.Visible = @(Get-VisibleSubscriptions)
        $ctx.Selection = Select-TargetSubscriptions $ctx.Visible
        $n = @($ctx.Selection.Selected).Count
        $status = if ($n -eq 0) { 'Fail' } elseif ($ctx.Selection.Missing.Count -gt 0) { 'Warn' } else { 'Pass' }
        $detail = "$($ctx.Visible.Count) subscriptions visible in Resource Graph$(if ($ManagementGroupId) { " under $($ManagementGroupId -join ', ')" }); $n selected."
        if ($ctx.Selection.Missing.Count -gt 0) { $detail += " Not visible: $($ctx.Selection.Missing -join ', ')." }
        & $add 'Subscription scope' $status $detail $(if ($status -ne 'Pass') { 'Grant Reader on the subscriptions/management group, check -TenantId, or fix the IDs.' } else { '' })
    }
    catch { & $add 'Subscription scope' 'Fail' $_.Exception.Message 'Grant Reader at the management group / subscriptions and verify -ManagementGroupId.' }

    # Cost API probe (consumes ~1 QPU per scope probed).
    $probeScopes = @()
    if ($CostDetailsScope) { $probeScopes += $CostDetailsScope }
    elseif ($ctx.Selection -and @($ctx.Selection.Selected).Count -gt 0) { $probeScopes += "/subscriptions/$(@($ctx.Selection.Selected)[0].SubscriptionId)" }
    $lastMonth = [datetime]::UtcNow.AddMonths(-1)
    $from = [datetime]::new($lastMonth.Year, $lastMonth.Month, 1).ToString('yyyy-MM-dd')
    $to = [datetime]::new($lastMonth.Year, $lastMonth.Month, 1).AddMonths(1).AddDays(-1).ToString('yyyy-MM-dd')
    foreach ($ps in $probeScopes) {
        $savedCfg = $script:Cfg
        $script:Cfg = [pscustomobject]@{ CostType = $CostType }
        $body = New-QueryBody -From $from -To $to
        $script:Cfg = $savedCfg
        $r = Invoke-ArmRequest -Method POST -Url "$ps/providers/Microsoft.CostManagement/query?api-version=$($script:ApiQuery)" -Body $body -Stage 'Cost API probe' -AllowFailure -MaxAttempts 3
        $script:SummaryAccess[$ps.ToLowerInvariant()] = if ($r.Status -in 200, 204) { 'OK' } elseif (Test-PermissionDenied $r) { 'Denied' } else { 'Unknown' }
        if ($r.Status -in 200, 204) { & $add "Cost Management access ($ps)" 'Pass' "Query API probe succeeded (HTTP $($r.Status); about 1 QPU consumed)." '' }
        elseif ($r.Status -in 401, 403) { & $add "Cost Management access ($ps)" 'Fail' "HTTP $($r.Status): $($r.ShortBody(300))" 'Grant Cost Management Reader (subscription/management group) or a billing reader role (EA enrollment reader / MCA billing profile reader) on billing scopes.' }
        else { & $add "Cost Management access ($ps)" 'Warn' "HTTP $($r.Status): $($r.ShortBody(300))" 'Verify the scope format and agreement type (see README troubleshooting).' }
    }

    # Optional scope-summary access (reconciliation and pricing/charge breakdowns). A denial here is not fatal:
    # the run skips those queries instead of failing them one by one.
    $summaryCandidates = if ($SkipScopeSummary) { @() } elseif ($SummaryScope) { @($SummaryScope) } elseif ($CostDetailsScope) { @($CostDetailsScope | Where-Object { Test-BillingScope $_ }) }
    elseif ($ManagementGroupId) { @($ManagementGroupId | ForEach-Object { "/providers/Microsoft.Management/managementGroups/$_" }) }
    else { @("/providers/Microsoft.Management/managementGroups/$($script:Auth.TenantId)") }
    foreach ($ss in @($summaryCandidates | Where-Object { $_ })) {
        $key = $ss.ToLowerInvariant()
        if (-not $script:SummaryAccess.ContainsKey($key)) {
            $savedCfg = $script:Cfg
            $script:Cfg = [pscustomobject]@{ CostType = $CostType }
            $body = New-QueryBody -From $from -To $to
            $script:Cfg = $savedCfg
            $r = Invoke-ArmRequest -Method POST -Url "$ss/providers/Microsoft.CostManagement/query?api-version=$($script:ApiQuery)" -Body $body -Stage 'Summary scope probe' -AllowFailure -MaxAttempts 3
            $script:SummaryAccess[$key] = if ($r.Status -in 200, 204) { 'OK' } elseif (Test-PermissionDenied $r) { 'Denied' } else { 'Unknown' }
            $detail = "HTTP $($r.Status)$(if ($r.Status -notin 200, 204) { ": $($r.ShortBody(200))" })"
        }
        else { $detail = 'checked above' }
        switch ($script:SummaryAccess[$key]) {
            'OK' { & $add "Summary scope ($ss)" 'Pass' "Reconciliation and pricing/charge breakdowns available ($detail)." '' }
            'Denied' { & $add "Summary scope ($ss)" 'Warn' "No Cost Management access ($detail). Reconciliation and pricing/charge breakdowns will be skipped; cost data is not affected." 'Grant Cost Management Reader on this scope, pass a scope you can read with -SummaryScope, or use -SkipScopeSummary.' }
            default { & $add "Summary scope ($ss)" 'Warn' "Probe inconclusive ($detail); the run will still try it." 'If it fails during the run, use -SummaryScope or -SkipScopeSummary.' }
        }
    }

    $br = Invoke-ArmRequest -Method GET -Url "/providers/Microsoft.Billing/billingAccounts?api-version=$($script:ApiBilling)" -Stage 'Billing accounts' -AllowFailure -MaxAttempts 2
    if ($br.Status -eq 200) {
        $accts = @((($br.Body | ConvertFrom-Json -Depth 20).value) | Where-Object { $_ })
        if ($accts.Count -gt 0) {
            $list = ($accts | ForEach-Object { "/providers/Microsoft.Billing/billingAccounts/$($_.name) [$((Get-PropValue $_.properties 'agreementType' '?'))] $((Get-PropValue $_.properties 'displayName' ''))" }) -join '; '
            & $add 'Billing scopes visible' 'Info' $list 'For 100+ subscriptions use -CostDetailsScope with an EA billing account or MCA billing profile (one report per month for the whole estate).'
        }
        else { & $add 'Billing scopes visible' 'Info' 'No billing accounts visible to this identity.' 'Per-subscription Cost Details/Query will be used. Ask for a billing reader role to enable billing-scope collection.' }
    }

    if ($ctx.Selection) {
        $n = @($ctx.Selection.Selected).Count
        $qpu = $n * $Months
        $hours = [math]::Round($qpu / (600 * $QpuBudgetPercent / 100), 1)
        & $add 'Query engine estimate' $(if ($hours -gt 4) { 'Info' } else { 'Pass' }) "Query engine needs >= $qpu QPU (~$hours h at $QpuBudgetPercent% of the 600 QPU/hour tenant quota) for $n subscriptions x $Months months." $(if ($hours -gt 4) { 'Use the Cost Details engine (default for larger scopes), preferably with -CostDetailsScope at billing scope.' } else { '' })
    }
    $ctx.Failed = @($checks | Where-Object Status -EQ 'Fail').Count -gt 0
    return [pscustomobject]$ctx
}
#endregion

#region ---------- run state & jobs ----------
function Save-RunState {
    param([string]$Status)
    if (-not $script:RunDir) { return }
    if ($Status) { $script:RunState.Status = $Status }
    $script:RunState.UpdatedUtc = [datetime]::UtcNow.ToString('o')
    $script:RunState.Stats = $script:Stats
    Save-JsonFile $script:RunState (Join-Path $script:RunDir 'run.json')
}

function New-CollectionJob {
    param([hashtable]$Props)
    $j = [ordered]@{
        Id = ''; Kind = ''; Scope = ''; ScopeKey = ''; SubscriptionId = ''; SubscriptionName = ''; MonthIndex = 0; MonthLabel = ''; From = ''; To = ''
        Dimension = ''; Optional = $false; State = 'Ready'; NotBefore = [datetime]::MinValue; Attempts = 0; Busy = $false; Url = $null; BodyJson = $null
        Header = $null; Pages = 0; Rows = [long]0; Links = $null; OutFile = ''; TmpFile = ''; OutDir = ''; PollUrl = $null; Polls = 0; Blobs = $null
        Resubmits = 0; AuthRetried = $false; Error = ''; HttpStatus = 0; Qpu = 1.0; Bytes = [long]0; StartedUtc = $null; CompletedUtc = $null; Note = ''
    }
    foreach ($k in $Props.Keys) { $j[$k] = $Props[$k] }
    return [pscustomobject]$j
}

function New-QueryJob {
    param([string]$Sub, [string]$SubName, [int]$MonthIndex, $Month)
    $dir = Join-Path $script:RunDir "data\query\$Sub"
    $out = Join-Path $dir "$($Month.Label).csv"
    $state = if (Test-Path -LiteralPath "$out.done") { 'Done' } else { 'Ready' }
    New-CollectionJob @{ Id = "Q|$Sub|$($Month.Label)"; Kind = 'Query'; Scope = "/subscriptions/$Sub"; ScopeKey = $Sub; SubscriptionId = $Sub; SubscriptionName = $SubName
        MonthIndex = $MonthIndex; MonthLabel = $Month.Label; From = $Month.Start; To = $Month.End; OutFile = $out; TmpFile = "$out.tmp"; OutDir = $dir; State = $state }
}

function New-JobList {
    param([object[]]$Subscriptions)
    $jobs = [System.Collections.Generic.List[object]]::new()
    $monthsArr = @($script:Cfg.MonthDefs)
    for ($mi = 0; $mi -lt $monthsArr.Count; $mi++) {
        $m = $monthsArr[$mi]
        if ($script:Cfg.Engine -eq 'Query') {
            foreach ($s in $Subscriptions) { $jobs.Add((New-QueryJob $s.SubscriptionId $s.SubscriptionName $mi $m)) }
        }
        elseif (@($script:Cfg.CostDetailsScopes).Count -gt 0) {
            foreach ($scope in $script:Cfg.CostDetailsScopes) {
                $key = ConvertTo-SafeName $scope
                $dir = Join-Path $script:RunDir "data\costdetails\$key\$($m.Label)"
                $state = if (Test-Path -LiteralPath (Join-Path $dir '_SUCCESS.json')) { 'Done' } else { 'Submit' }
                $jobs.Add((New-CollectionJob @{ Id = "CD|$key|$($m.Label)"; Kind = 'CostDetails'; Scope = $scope; ScopeKey = $key; MonthIndex = $mi; MonthLabel = $m.Label; From = $m.Start; To = $m.End; OutDir = $dir; State = $state }))
            }
        }
        else {
            foreach ($s in $Subscriptions) {
                $dir = Join-Path $script:RunDir "data\costdetails\sub_$($s.SubscriptionId)\$($m.Label)"
                if (Test-Path -LiteralPath (Join-Path $dir '_FALLBACK.json')) { $jobs.Add((New-QueryJob $s.SubscriptionId $s.SubscriptionName $mi $m)); continue }
                $state = if (Test-Path -LiteralPath (Join-Path $dir '_SUCCESS.json')) { 'Done' } else { 'Submit' }
                $jobs.Add((New-CollectionJob @{ Id = "CD|$($s.SubscriptionId)|$($m.Label)"; Kind = 'CostDetails'; Scope = "/subscriptions/$($s.SubscriptionId)"; ScopeKey = $s.SubscriptionId
                            SubscriptionId = $s.SubscriptionId; SubscriptionName = $s.SubscriptionName; MonthIndex = $mi; MonthLabel = $m.Label; From = $m.Start; To = $m.End; OutDir = $dir; State = $state }))
            }
        }
        foreach ($scope in @($script:Cfg.SummaryScopes)) {
            foreach ($dim in @($script:Cfg.SummaryDims)) {
                $key = ConvertTo-SafeName $scope
                $dir = Join-Path $script:RunDir "data\scope\$dim"
                $out = Join-Path $dir "$key`_$($m.Label).csv"
                $state = if (Test-Path -LiteralPath "$out.done") { 'Done' } else { 'Ready' }
                $jobs.Add((New-CollectionJob @{ Id = "S|$dim|$key|$($m.Label)"; Kind = 'Scope'; Scope = $scope; ScopeKey = $key; Dimension = $dim; Optional = $true
                            MonthIndex = $mi; MonthLabel = $m.Label; From = $m.Start; To = $m.End; OutFile = $out; TmpFile = "$out.tmp"; OutDir = $dir; State = $state }))
            }
        }
    }
    foreach ($j in $jobs) {
        if ($j.State -eq 'Done' -and -not (Test-JobOutput $j)) {
            if ($script:Mode -eq 'Rebuild') { $j.State = 'Failed'; $j.Error = 'Completion marker present but data files are missing or have an unexpected size.' }
            else {
                Write-Log -Level WARN "$($j.Id): completion marker does not match files on disk; collecting again."
                foreach ($m in @((Join-Path $j.OutDir '_SUCCESS.json'), "$($j.OutFile).done")) { if ($m -and (Test-Path -LiteralPath $m)) { Remove-Item -LiteralPath $m -Force } }
                $j.State = if ($j.Kind -eq 'CostDetails') { 'Submit' } else { 'Ready' }
            }
        }
        elseif ($j.State -ne 'Done' -and $script:Mode -eq 'Rebuild') { $j.State = 'Failed'; $j.Error = 'Not collected in the original run (rebuild cannot download data).' }
        if ($j.State -eq 'Failed') { Add-RunError -Warning:$j.Optional -Stage "$($j.Kind)" -Scope $(if ($j.SubscriptionId) { $j.SubscriptionId } else { $j.Scope }) -Month $j.MonthLabel -Message $j.Error }
    }
    return , $jobs
}
#endregion

#region ---------- scheduler ----------
function Get-QpuWindowSums {
    $now = [datetime]::UtcNow
    while ($script:QpuLog.Count -gt 0 -and ($now - $script:QpuLog.Peek().T).TotalSeconds -ge 3600) { [void]$script:QpuLog.Dequeue() }
    $s10 = 0.0; $s60 = 0.0; $s3600 = 0.0
    foreach ($e in $script:QpuLog) {
        $age = ($now - $e.T).TotalSeconds
        $s3600 += $e.Q
        if ($age -lt 60) { $s60 += $e.Q }
        if ($age -lt 10) { $s10 += $e.Q }
    }
    return @{ S10 = $s10; S60 = $s60; S3600 = $s3600 }
}

function Test-QpuAvailable {
    param([hashtable]$Sums, [double]$Qpu)
    $f = $QpuBudgetPercent / 100.0
    return (($Sums.S10 + $Qpu) -le [math]::Max(1, 12 * $f)) -and (($Sums.S60 + $Qpu) -le [math]::Max(1, 60 * $f)) -and (($Sums.S3600 + $Qpu) -le [math]::Max(1, 600 * $f))
}

function Test-ScopeSlot {
    param([string]$Key)
    $now = [datetime]::UtcNow
    $q = $script:ScopeCalls[$Key]
    if (-not $q) { return $true }
    while ($q.Count -gt 0 -and ($now - $q.Peek()).TotalSeconds -ge 60) { [void]$q.Dequeue() }
    return $q.Count -lt $MaxCallsPerScopePerMinute
}

function Register-ScopeCall {
    param([string]$Key)
    if (-not $script:ScopeCalls.ContainsKey($Key)) { $script:ScopeCalls[$Key] = [System.Collections.Generic.Queue[datetime]]::new() }
    $script:ScopeCalls[$Key].Enqueue([datetime]::UtcNow)
}

function Set-JobFailed {
    param($Job, [string]$Message, [int]$Status = 0, [switch]$Quiet)
    $Job.State = 'Failed'; $Job.Error = $Message; $Job.HttpStatus = $Status; $Job.Busy = $false
    $Job.CompletedUtc = [datetime]::UtcNow.ToString('o')
    if ($Job.TmpFile -and (Test-Path -LiteralPath $Job.TmpFile)) { Remove-Item -LiteralPath $Job.TmpFile -Force -ErrorAction SilentlyContinue }
    if ($Quiet) { return }
    $scope = if ($Job.SubscriptionId) { $Job.SubscriptionId } else { $Job.Scope }
    Add-RunError -Warning:$Job.Optional -Stage "$($Job.Kind)$(if ($Job.Dimension) { ":$($Job.Dimension)" })" -Scope $scope -Month $Job.MonthLabel -HttpStatus $Status -Message $Message
}

# Circuit breaker: after the first authorization denial on a scope, every remaining job for that scope is skipped
# (one warning per scope instead of one per job, and no wasted calls against the per-scope rate limit).
function Set-ScopeDenied {
    param($Job, [AzCostReport.HttpResult]$R)
    $key = $Job.ScopeKey
    if ($script:DeniedScopes.ContainsKey($key)) { Skip-DeniedJob $Job; return }
    $script:DeniedScopes[$key] = [pscustomobject]@{ Scope = $Job.Scope; Kind = $Job.Kind; Optional = [bool]$Job.Optional; Status = $R.Status; Message = $R.ShortBody(400); Skipped = 0 }
    Set-JobFailed $Job "Access denied (HTTP $($R.Status)): $($R.ShortBody(400))" $R.Status
}

function Skip-DeniedJob {
    param($Job)
    $d = $script:DeniedScopes[$Job.ScopeKey]
    $d.Skipped++
    Set-JobFailed $Job "Skipped: access to $($d.Scope) was denied (HTTP $($d.Status))." $d.Status -Quiet
}

function Set-JobRetry {
    param($Job, [AzCostReport.HttpResult]$Result, [string]$Api)
    $Job.Attempts++
    $script:Stats.Retries++
    if ($Result.Status -eq 429) { $script:Stats.Throttled++ }
    $wait = Get-RetryDelaySeconds $Result $Job.Attempts
    $until = [datetime]::UtcNow.AddSeconds($wait)
    if ($Result.Status -eq 429) {
        if ($Result.IsTenantWideThrottle()) {
            if ($until -gt $script:PauseUntil[$Api]) { $script:PauseUntil[$Api] = $until }
            Write-Log -Level DEBUG "$Api tenant-wide throttle; pausing $Api calls for ${wait}s"
        }
        else {
            $key = "$Api|$($Job.ScopeKey)"
            if ($until -gt $script:ScopePauseUntil[$key]) { $script:ScopePauseUntil[$key] = $until }
        }
    }
    if ($Job.Attempts -gt $MaxRetries) { Set-JobFailed $Job "Gave up after $($Job.Attempts) attempts: HTTP $($Result.Status) $($Result.ShortBody(500))" $Result.Status; return }
    $Job.NotBefore = $until
    Write-Log -Level DEBUG "$($Job.Id): HTTP $($Result.Status), retry $($Job.Attempts) in ${wait}s"
}

function Complete-FileJob {
    param($Job)
    Move-Item -LiteralPath $Job.TmpFile -Destination $Job.OutFile -Force
    Save-JsonFile ([ordered]@{ Rows = $Job.Rows; Pages = $Job.Pages; Aggregation = $script:QueryAggName; CompletedUtc = [datetime]::UtcNow.ToString('o') }) "$($Job.OutFile).done"
    $Job.State = 'Done'; $Job.CompletedUtc = [datetime]::UtcNow.ToString('o')
}

function Reset-FileJob {
    param($Job)
    $Job.Url = $null; $Job.BodyJson = $null; $Job.Pages = 0; $Job.Rows = 0; $Job.Header = $null; $Job.Links = $null; $Job.State = 'Ready'
    if (Test-Path -LiteralPath $Job.TmpFile) { Remove-Item -LiteralPath $Job.TmpFile -Force }
}

function Convert-JobToQuery {
    param($Job, [string]$Reason)
    $null = New-Item -ItemType Directory -Path $Job.OutDir -Force
    Save-JsonFile ([ordered]@{ Reason = $Reason; TimeUtc = [datetime]::UtcNow.ToString('o') }) (Join-Path $Job.OutDir '_FALLBACK.json')
    $m = @($script:Cfg.MonthDefs)[$Job.MonthIndex]
    $q = New-QueryJob $Job.SubscriptionId $Job.SubscriptionName $Job.MonthIndex $m
    foreach ($p in 'Kind', 'Id', 'Scope', 'ScopeKey', 'OutFile', 'TmpFile', 'OutDir', 'State') { $Job.$p = $q.$p }
    $Job.Attempts = 0; $Job.NotBefore = [datetime]::MinValue; $Job.Busy = $false; $Job.Note = "Cost Details unavailable ($Reason); Query API used."
    $script:Stats.Fallbacks++
    if ($script:Stats.Fallbacks -le 20) { Write-Log -Level WARN "$($Job.SubscriptionId) $($Job.MonthLabel): $($Job.Note)" }
}

function Start-ApiCall {
    param($Job, [string]$Method, [string]$Url, [string]$Body, $Inflight)
    $task = [AzCostReport.Http]::SendAsync($Method, $Url, (Get-ArmToken), $Body, $RequestTimeoutSeconds)
    $Job.Busy = $true
    if (-not $Job.StartedUtc) { $Job.StartedUtc = [datetime]::UtcNow.ToString('o') }
    $script:Stats.ApiCalls++
    $Inflight.Add([pscustomobject]@{ Job = $Job; Task = $task; Type = 'api'; Blob = $null })
}

function Complete-QueryCall {
    param($Job, [AzCostReport.HttpResult]$R)
    $consumed = $R.GetHeader('x-ms-ratelimit-microsoft.costmanagement-qpu-consumed')
    if ($consumed) { $c = 0.0; if ([double]::TryParse($consumed.Split(',')[0], [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$c) -and $c -gt $Job.Qpu) { $script:QpuLog.Enqueue([pscustomobject]@{ T = [datetime]::UtcNow; Q = ($c - $Job.Qpu) }); $script:Stats.QpuUsed += ($c - $Job.Qpu) } }
    if ($R.Status -eq 200) {
        $w = [System.IO.StreamWriter]::new($Job.TmpFile, $Job.Pages -gt 0, $script:Utf8NoBom, 1MB)
        try { $page = [AzCostReport.QueryPage]::Convert($R.Body, $w, $Job.Pages -eq 0) }
        catch { $w.Dispose(); Set-JobFailed $Job "Malformed Cost Management response: $($_.Exception.Message)" 200; return }
        finally { $w.Dispose() }
        if ($Job.Pages -gt 0 -and $page.Header -ne $Job.Header) { Set-JobFailed $Job "Column layout changed between pages ($($Job.Header) vs $($page.Header))." 200; return }
        $Job.Header = $page.Header; $Job.Pages++; $Job.Rows += $page.Rows; $Job.Attempts = 0
        if ($page.NextLink) {
            if (-not $Job.Links) { $Job.Links = [System.Collections.Generic.HashSet[string]]::new() }
            if (-not $Job.Links.Add($page.NextLink)) { Set-JobFailed $Job 'Repeated nextLink; aborting to avoid duplicate rows.' 200; return }
            if ($page.Rows -eq 0) { Set-JobFailed $Job 'Empty page with a nextLink.' 200; return }
            $Job.Url = $page.NextLink
        }
        else { Complete-FileJob $Job }
        return
    }
    if ($R.Status -eq 204) {
        if ($Job.Pages -eq 0) { [System.IO.File]::WriteAllText($Job.TmpFile, '', $script:Utf8NoBom) }
        $Job.Note = 'No cost data (HTTP 204).'
        Complete-FileJob $Job
        return
    }
    if (Test-RetryableStatus $R.Status) { Set-JobRetry $Job $R 'Query'; return }
    if (Test-PermissionDenied $R) { Set-ScopeDenied $Job $R; return }
    if ($R.Status -eq 401 -and -not $Job.AuthRetried) { $Job.AuthRetried = $true; $null = Get-ArmToken -Force; return }
    $body = $R.ShortBody(1000)
    if ($R.Status -eq 400 -and $Job.Url -match '[?&]\$top=' -and $body -match '\$top|top') {
        if ($script:QueryUseTop) { $script:QueryUseTop = $false; Write-Log -Level WARN 'Query API rejected $top; continuing with the default page size.' }
        Reset-FileJob $Job; return
    }
    if ($R.Status -eq 400 -and $Job.BodyJson -match '"name":"Cost"' -and $body -match 'aggregation|PreTaxCost|column') {
        if ($script:QueryAggName -eq 'Cost') { $script:QueryAggName = 'PreTaxCost'; Write-Log -Level WARN "Query API rejected aggregation column 'Cost'; switching to 'PreTaxCost'." }
        Reset-FileJob $Job; return
    }
    Set-JobFailed $Job "HTTP $($R.Status): $body" $R.Status
}

function Set-CostDetailsResult {
    param($Job, [string]$Body)
    $o = $Body | ConvertFrom-Json -Depth 30
    $status = [string](Get-PropValue $o 'status' '')
    switch -Regex ($status) {
        '^Completed$' {
            $manifest = Get-PropValue $o 'manifest'
            $blobs = @(Get-PropValue $manifest 'blobs' @()) | Where-Object { $_ }
            $gz = [bool](Get-PropValue $manifest 'compressData' $false)
            $null = New-Item -ItemType Directory -Path $Job.OutDir -Force
            Get-ChildItem -LiteralPath $Job.OutDir -File -ErrorAction SilentlyContinue | Remove-Item -Force
            $list = [System.Collections.Generic.List[object]]::new()
            $i = 0
            foreach ($b in $blobs) {
                $list.Add([pscustomobject]@{ Url = [string]$b.blobLink; Path = (Join-Path $Job.OutDir ('part_{0:000}.csv{1}' -f $i, $(if ($gz) { '.gz' } else { '' }))); Done = $false; Inflight = $false; Attempts = 0; NotBefore = [datetime]::MinValue; Bytes = [long](Get-PropValue $b 'byteCount' 0) })
                $i++
            }
            $Job.Blobs = $list
            $Job.Note = "validTill $(Get-PropValue $o 'validTill' '')"
            if ($list.Count -eq 0) { Complete-CostDetailsJob $Job 'NoBlobs' } else { $Job.State = 'Download'; $Job.Attempts = 0 }
        }
        '^NoDataFound$' { Complete-CostDetailsJob $Job 'NoDataFound' }
        '^Failed$' {
            $err = (Get-PropValue $o 'error' '') | ConvertTo-Json -Compress -Depth 5
            if ($Job.Resubmits -lt 2) { $Job.Resubmits++; $Job.State = 'Submit'; $Job.NotBefore = [datetime]::UtcNow.AddSeconds(60); Write-Log -Level WARN "$($Job.Id): report generation failed ($err); resubmitting." }
            else { Set-JobFailed $Job "Report generation failed: $err" 200 }
        }
        default { $Job.NotBefore = [datetime]::UtcNow.AddSeconds(30) }
    }
}

function Complete-CostDetailsJob {
    param($Job, [string]$Outcome)
    $null = New-Item -ItemType Directory -Path $Job.OutDir -Force
    $files = @($Job.Blobs | Where-Object { $_ } | ForEach-Object { [ordered]@{ Name = (Split-Path $_.Path -Leaf); Bytes = (Get-Item -LiteralPath $_.Path).Length } })
    $info = [ordered]@{ Outcome = $Outcome; Scope = $Job.Scope; Month = $Job.MonthLabel; Metric = $script:Cfg.CostType; Files = $files; Bytes = $Job.Bytes; CompletedUtc = [datetime]::UtcNow.ToString('o') }
    Save-JsonFile $info (Join-Path $Job.OutDir '_SUCCESS.json')
    $Job.State = 'Done'; $Job.CompletedUtc = [datetime]::UtcNow.ToString('o'); $Job.Busy = $false
}

# Verifies that completion markers still match the files on disk (resume/rebuild safety).
function Test-JobOutput {
    param($Job)
    if ($Job.Kind -eq 'CostDetails') {
        $marker = Join-Path $Job.OutDir '_SUCCESS.json'
        if (-not (Test-Path -LiteralPath $marker)) { return $false }
        try { $info = Get-Content -LiteralPath $marker -Raw | ConvertFrom-Json } catch { return $false }
        $files = @(Get-PropValue $info 'Files' @())
        if ($files.Count -eq 0 -and (Get-PropValue $info 'Outcome' '') -eq 'Completed') { return $false }
        foreach ($f in $files) {
            $p = Join-Path $Job.OutDir $f.Name
            if (-not (Test-Path -LiteralPath $p) -or (Get-Item -LiteralPath $p).Length -ne [long]$f.Bytes) { return $false }
        }
        return $true
    }
    if (-not (Test-Path -LiteralPath "$($Job.OutFile).done") -or -not (Test-Path -LiteralPath $Job.OutFile)) { return $false }
    return $true
}

function Complete-CostDetailsCall {
    param($Job, [AzCostReport.HttpResult]$R)
    $phase = $Job.State
    if (Test-PermissionDenied $R) { Set-ScopeDenied $Job $R; return }
    if ($R.Status -eq 401 -and -not $Job.AuthRetried) { $Job.AuthRetried = $true; $null = Get-ArmToken -Force; return }
    if ($phase -eq 'Submit') {
        if ($R.Status -eq 202) {
            $loc = $R.GetHeader('Location')
            if (-not $loc) { Set-JobFailed $Job 'Report request accepted without a Location header.' 202; return }
            $Job.PollUrl = $loc; $Job.State = 'Poll'; $Job.Polls = 0; $Job.Attempts = 0
            $Job.NotBefore = [datetime]::UtcNow.AddSeconds([math]::Max(10, $R.GetRetryAfterSeconds()))
            return
        }
        if ($R.Status -eq 200) { Set-CostDetailsResult $Job $R.Body; return }
        if ($R.Status -eq 204) { Complete-CostDetailsJob $Job 'NoContent'; return }
        if ($R.Status -in 400, 404, 422 -and $Job.SubscriptionId -and $script:Cfg.AllowFallback -ne $false) { Convert-JobToQuery $Job "HTTP $($R.Status): $($R.ShortBody(300))"; return }
        if (Test-RetryableStatus $R.Status) { Set-JobRetry $Job $R 'CostDetails'; return }
        Set-JobFailed $Job "HTTP $($R.Status): $($R.ShortBody(1000))" $R.Status
        return
    }
    # Poll phase
    if ($R.Status -eq 202) {
        $Job.Attempts = 0
        $Job.Polls++
        if ($Job.Polls -gt 1440) { Set-JobFailed $Job 'Report not ready after 1440 polls.' 202; return }
        $Job.NotBefore = [datetime]::UtcNow.AddSeconds([math]::Max(15, $R.GetRetryAfterSeconds()))
        return
    }
    if ($R.Status -eq 200) { Set-CostDetailsResult $Job $R.Body; return }
    if ($R.Status -eq 404 -and $Job.Resubmits -lt 2) { $Job.Resubmits++; $Job.State = 'Submit'; return }
    if (Test-RetryableStatus $R.Status) { Set-JobRetry $Job $R 'CostDetails'; return }
    Set-JobFailed $Job "Polling failed: HTTP $($R.Status): $($R.ShortBody(1000))" $R.Status
}

function Complete-Download {
    param($Job, $Blob, [AzCostReport.HttpResult]$R)
    $Blob.Inflight = $false
    if ($Job.State -ne 'Download') { return }
    if ($R.Status -eq 200) {
        if ($Blob.Bytes -gt 0 -and $R.Bytes -ne $Blob.Bytes) {
            Remove-Item -LiteralPath $Blob.Path -Force -ErrorAction SilentlyContinue
            $Blob.Attempts++
            if ($Blob.Attempts -gt $MaxRetries) { Set-JobFailed $Job "Downloaded $($R.Bytes) bytes but the manifest declares $($Blob.Bytes) bytes (after $($Blob.Attempts) attempts)." 200; return }
            $Blob.NotBefore = [datetime]::UtcNow.AddSeconds(5 * $Blob.Attempts)
            Write-Log -Level WARN "$($Job.Id): incomplete download ($($R.Bytes) of $($Blob.Bytes) bytes); retrying."
            return
        }
        $Blob.Done = $true; $Job.Bytes += $R.Bytes; $script:Stats.BytesDownloaded += $R.Bytes
        if (@($Job.Blobs | Where-Object { -not $_.Done }).Count -eq 0 -and @($Job.Blobs | Where-Object { $_.Inflight }).Count -eq 0) { Complete-CostDetailsJob $Job 'Completed' }
        return
    }
    if ($R.Status -in 403, 404 -and $Job.Resubmits -lt 3) {
        $Job.Resubmits++; $Job.State = 'Submit'; $Job.NotBefore = [datetime]::UtcNow.AddSeconds(5)
        Write-Log -Level WARN "$($Job.Id): download link rejected (HTTP $($R.Status), likely expired); requesting a new report."
        return
    }
    $Blob.Attempts++
    if ($Blob.Attempts -gt $MaxRetries) { Set-JobFailed $Job "Download failed after $($Blob.Attempts) attempts: HTTP $($R.Status) $($R.ShortBody(300))" $R.Status; return }
    $Blob.NotBefore = [datetime]::UtcNow.AddSeconds((Get-RetryDelaySeconds $R $Blob.Attempts))
}

function Invoke-TryStartJob {
    # Returns 'started', 'blocked-global' (stop pulling new jobs), 'blocked-scope' (defer this job) or 'not-ready'.
    param($Job, [hashtable]$C, $Inflight)
    $now = $C.Now
    if ($Job.Busy -or $Job.State -in 'Done', 'Failed' -or $Job.NotBefore -gt $now) { return 'not-ready' }
    if ($script:DeniedScopes.ContainsKey($Job.ScopeKey)) { Skip-DeniedJob $Job; return 'not-ready' }
    $api = if ($Job.State -eq 'Ready') { 'Query' } else { 'CostDetails' }
    if ($Job.State -ne 'Download' -and $script:ScopePauseUntil["$api|$($Job.ScopeKey)"] -gt $now) { return 'blocked-scope' }
    switch ($Job.State) {
        'Ready' {
            if ($C.Api -ge $MaxConcurrency -or $script:PauseUntil.Query -gt $now -or -not (Test-QpuAvailable $C.Sums $Job.Qpu)) { return 'blocked-global' }
            if (-not (Test-ScopeSlot $Job.ScopeKey)) { return 'blocked-scope' }
            if (-not $Job.Url) {
                $groupBy = if ($Job.Kind -eq 'Scope') { @('SubscriptionId', $Job.Dimension) | Where-Object { $_ } }
                elseif ($script:Cfg.SecondaryDim -eq 'None') { @('ResourceId') } else { @('ResourceId', $script:Cfg.SecondaryDim) }
                $Job.Url = Get-QueryUrl $Job.Scope
                $Job.BodyJson = New-QueryBody -From $Job.From -To $Job.To -GroupBy $groupBy -Filter (Get-QueryFilter)
                $null = New-Item -ItemType Directory -Path $Job.OutDir -Force
            }
            $script:QpuLog.Enqueue([pscustomobject]@{ T = $now; Q = $Job.Qpu }); $script:Stats.QpuUsed += $Job.Qpu
            $C.Sums.S10 += $Job.Qpu; $C.Sums.S60 += $Job.Qpu; $C.Sums.S3600 += $Job.Qpu
            Register-ScopeCall $Job.ScopeKey
            Start-ApiCall $Job 'POST' $Job.Url $Job.BodyJson $Inflight
            $C.Api++
            return 'started'
        }
        'Submit' {
            if ($C.Api -ge $MaxConcurrency -or $script:PauseUntil.CostDetails -gt $now -or $C.Open -ge $MaxConcurrentReports) { return 'blocked-global' }
            if ([int]$C.PerScope[$Job.ScopeKey] -ge $MaxReportsPerScope) { return 'blocked-scope' }
            if (-not (Test-ScopeSlot $Job.ScopeKey)) { return 'blocked-scope' }
            $body = [ordered]@{ metric = $script:Cfg.CostType; timePeriod = [ordered]@{ start = $Job.From; end = $Job.To } } | ConvertTo-Json -Compress
            Register-ScopeCall $Job.ScopeKey
            Start-ApiCall $Job 'POST' "$($script:ArmUrl)$($Job.Scope)/providers/Microsoft.CostManagement/generateCostDetailsReport?api-version=$($script:ApiCostDetails)" $body $Inflight
            $C.Api++; $C.Open++; $C.PerScope[$Job.ScopeKey] = 1 + [int]$C.PerScope[$Job.ScopeKey]
            return 'started'
        }
        'Poll' {
            if ($C.Api -ge $MaxConcurrency -or $script:PauseUntil.CostDetails -gt $now) { return 'blocked-global' }
            Start-ApiCall $Job 'GET' $Job.PollUrl $null $Inflight
            $C.Api++
            return 'started'
        }
        'Download' {
            foreach ($blob in $Job.Blobs) {
                if ($C.Dl -ge $MaxConcurrentDownloads) { return 'blocked-global' }
                if ($blob.Done -or $blob.Inflight -or $blob.NotBefore -gt $now) { continue }
                $blob.Inflight = $true
                $Inflight.Add([pscustomobject]@{ Job = $Job; Task = [AzCostReport.Http]::DownloadAsync($blob.Url, $blob.Path, [math]::Max(3600, $RequestTimeoutSeconds)); Type = 'download'; Blob = $blob })
                $C.Dl++
            }
            return 'started'
        }
    }
    return 'not-ready'
}

# Scales to tens of thousands of jobs: untouched jobs wait in FIFO queues; only started (working) jobs are scanned.
function Invoke-CollectionScheduler {
    param([System.Collections.Generic.List[object]]$Jobs)
    $pendingQuery = [System.Collections.Generic.Queue[object]]::new()
    $pendingReports = [System.Collections.Generic.Queue[object]]::new()
    $working = [System.Collections.Generic.List[object]]::new()
    foreach ($j in $Jobs) {
        if ($j.State -in 'Done', 'Failed') { continue }
        if ($j.Kind -in 'Query', 'Scope' -and (Test-Path -LiteralPath $j.TmpFile)) { Remove-Item -LiteralPath $j.TmpFile -Force }
        if ($j.Kind -eq 'CostDetails') { $pendingReports.Enqueue($j) } else { $pendingQuery.Enqueue($j) }
    }
    $total = $Jobs.Count
    $preDone = $total - $pendingQuery.Count - $pendingReports.Count
    Write-Log "Collection: $total jobs ($preDone already complete from a previous run), engine $($script:Cfg.Engine)."
    if ($pendingQuery.Count + $pendingReports.Count -eq 0) { return }
    $inflight = [System.Collections.Generic.List[object]]::new()
    $started = [datetime]::UtcNow
    $lastLog = [datetime]::UtcNow
    $lastProgress = [datetime]::MinValue

    while ($pendingQuery.Count + $pendingReports.Count + $working.Count + $inflight.Count -gt 0) {
        $now = [datetime]::UtcNow
        $C = @{ Now = $now; Api = 0; Dl = 0; Open = 0; PerScope = @{}; Sums = (Get-QpuWindowSums) }
        foreach ($e in $inflight) { if ($e.Type -eq 'api') { $C.Api++ } else { $C.Dl++ } }
        foreach ($j in $working) {
            # A report counts as open from the moment its submit request is in flight until it completes.
            if ($j.Kind -eq 'CostDetails' -and ($j.State -in 'Poll', 'Download' -or ($j.State -eq 'Submit' -and $j.Busy))) {
                $C.Open++; $C.PerScope[$j.ScopeKey] = 1 + [int]$C.PerScope[$j.ScopeKey]
            }
        }
        foreach ($j in $working) { $null = Invoke-TryStartJob $j $C $inflight }
        foreach ($queue in @($pendingQuery, $pendingReports)) {
            $deferred = 0
            while ($queue.Count -gt 0 -and $deferred -lt 50) {
                $j = $queue.Peek()
                $res = Invoke-TryStartJob $j $C $inflight
                if ($res -eq 'blocked-global') { break }
                [void]$queue.Dequeue()
                if ($res -eq 'blocked-scope') { $j.NotBefore = $now.AddSeconds(5); $deferred++ }
                $working.Add($j)
            }
        }

        if ($inflight.Count -eq 0) {
            $next = [datetime]::MaxValue
            foreach ($j in $working) { if ($j.State -notin 'Done', 'Failed' -and $j.NotBefore -lt $next) { $next = $j.NotBefore } }
            $waitMs = 1000
            if ($next -ne [datetime]::MaxValue -and $next -gt $now) { $waitMs = [math]::Min(2000, [math]::Max(100, ($next - $now).TotalMilliseconds)) }
            $pause = @($script:PauseUntil.Values | Where-Object { $_ -gt $now } | Sort-Object | Select-Object -First 1)
            if ($pause.Count -gt 0) { $waitMs = [math]::Min(2000, [math]::Max(100, ($pause[0] - $now).TotalMilliseconds)) }
            Start-Sleep -Milliseconds ([int]$waitMs)
        }
        else {
            $tasks = [System.Threading.Tasks.Task[]]@(foreach ($e in $inflight) { $e.Task })
            $null = [System.Threading.Tasks.Task]::WaitAny($tasks, 1000)
            for ($i = $inflight.Count - 1; $i -ge 0; $i--) {
                $e = $inflight[$i]
                if (-not $e.Task.IsCompleted) { continue }
                $inflight.RemoveAt($i)
                $r = $e.Task.GetAwaiter().GetResult()
                $job = $e.Job
                try {
                    if ($e.Type -eq 'download') { Complete-Download $job $e.Blob $r; continue }
                    $job.Busy = $false
                    if ($job.State -in 'Done', 'Failed') { continue }
                    if ($job.Kind -in 'Query', 'Scope') { Complete-QueryCall $job $r } else { Complete-CostDetailsCall $job $r }
                }
                catch { Set-JobFailed $job "Unexpected error: $($_.Exception.Message)" $r.Status }
            }
        }
        for ($i = $working.Count - 1; $i -ge 0; $i--) {
            $w = $working[$i]
            if ($w.State -in 'Done', 'Failed' -and -not $w.Busy) { $working.RemoveAt($i) }
        }

        if ((([datetime]::UtcNow) - $lastProgress).TotalSeconds -ge 2) {
            $done = 0; $failed = 0
            foreach ($j in $Jobs) { if ($j.State -eq 'Done') { $done++ } elseif ($j.State -eq 'Failed') { $failed++ } }
            $elapsed = ([datetime]::UtcNow - $started)
            $newlyDone = [math]::Max(0, $done + $failed - $preDone)
            $eta = if ($newlyDone -gt 0) { [timespan]::FromSeconds($elapsed.TotalSeconds / $newlyDone * ($total - $done - $failed)) } else { $null }
            $status = "{0}/{1} done, {2} failed, {3} in flight, {4} queued | QPU/h {5:N0} | {6:N1} MB downloaded{7}" -f $done, $total, $failed, $inflight.Count, ($pendingQuery.Count + $pendingReports.Count), $C.Sums.S3600, ($script:Stats.BytesDownloaded / 1MB), $(if ($eta) { " | ETA {0:d\.hh\:mm\:ss}" -f $eta } else { '' })
            Write-Progress -Id 1 -Activity 'Collecting cost data' -Status $status -PercentComplete ([math]::Min(100, 100 * ($done + $failed) / [math]::Max(1, $total)))
            if (([datetime]::UtcNow - $lastLog).TotalSeconds -ge 60) { Write-Log $status; $lastLog = [datetime]::UtcNow; Save-RunState }
            $lastProgress = [datetime]::UtcNow
        }
    }
    Write-Progress -Id 1 -Activity 'Collecting cost data' -Completed
    $done = 0; $failed = 0
    foreach ($j in $Jobs) { if ($j.State -eq 'Done') { $done++ } elseif ($j.State -eq 'Failed') { $failed++ } }
    Write-Log "Collection finished: $done done, $failed failed, $($script:Stats.ApiCalls) API calls, $($script:Stats.Throttled) throttled responses, $($script:Stats.Fallbacks) Cost Details->Query fallbacks."
    foreach ($d in $script:DeniedScopes.Values) {
        if ($d.Skipped -gt 0) {
            $what = if ($d.Optional) { 'optional scope-summary queries (reconciliation / pricing breakdowns)' } else { "$($d.Kind) jobs" }
            Add-RunError -Warning:$d.Optional -Stage 'Access denied' -Scope $d.Scope -HttpStatus $d.Status -Message "Skipped $($d.Skipped) more $what for this scope after the first denial. Grant Cost Management Reader there, or use -SummaryScope / -SkipScopeSummary."
        }
    }
}
#endregion

#region ---------- aggregation & analysis outputs ----------
function New-CostEngineInstance {
    $defs = @($script:Cfg.MonthDefs)
    $first = [string]$defs[0].Label
    $complete = @($defs | Where-Object { $_.Complete }).Count
    $e = [AzCostReport.CostEngine]::new([int]$first.Substring(0, 4), [int]$first.Substring(5, 2), $defs.Count, $complete, [string[]]@($script:Cfg.TagName))
    foreach ($s in $script:AllSubscriptions) { $e.SetSubscriptionInfo($s.SubscriptionId, $s.SubscriptionName, $s.ManagementGroup, $s.ManagementGroupPath, $s.State, $s.OfferQuotaId) }
    if ($script:Cfg.RestrictSubscriptions) { $e.RestrictToSubscriptions([string[]]@($script:SelectedSubscriptions | ForEach-Object SubscriptionId)) }
    if ($script:Cfg.ExcludeSubscriptionId) { $e.ExcludeSubscriptions([string[]]@($script:Cfg.ExcludeSubscriptionId)) }
    foreach ($k in $script:Cfg.Filters.Keys) { $v = @($script:Cfg.Filters[$k]); if ($v.Count -gt 0) { $e.SetFilter($k, [string[]]$v) } }
    foreach ($k in $script:Cfg.Tag.Keys) { $e.AddTagFilter($k, [string[]]@($script:Cfg.Tag[$k])) }
    return $e
}

function Invoke-Aggregation {
    param($CostEngine, [System.Collections.Generic.List[object]]$Jobs)
    $files = [System.Collections.Generic.List[object]]::new()
    foreach ($j in $Jobs) {
        if ($j.State -ne 'Done') { continue }
        switch ($j.Kind) {
            'Query' { $files.Add([pscustomobject]@{ Path = $j.OutFile; Job = $j; Kind = 'Detail' }) }
            'Scope' { $files.Add([pscustomobject]@{ Path = $j.OutFile; Job = $j; Kind = 'Scope' }) }
            'CostDetails' {
                foreach ($f in (Get-ChildItem -LiteralPath $j.OutDir -File -Filter 'part_*' -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*.partial' } | Sort-Object Name)) {
                    $files.Add([pscustomobject]@{ Path = $f.FullName; Job = $j; Kind = 'Detail' })
                }
            }
        }
    }
    $totalBytes = ($files | ForEach-Object { (Get-Item -LiteralPath $_.Path).Length } | Measure-Object -Sum).Sum
    Write-Log ("Aggregating {0} files ({1:N1} MB)..." -f $files.Count, ($totalBytes / 1MB))
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $i = 0; $doneBytes = 0
    foreach ($f in $files) {
        $i++
        $len = (Get-Item -LiteralPath $f.Path).Length
        Write-Progress -Id 3 -Activity 'Aggregating cost data' -Status ("{0}/{1}: {2}" -f $i, $files.Count, (Split-Path $f.Path -Leaf)) -PercentComplete ([math]::Min(100.0, 100.0 * $doneBytes / [math]::Max(1.0, [double]$totalBytes)))
        try {
            if ($f.Kind -eq 'Scope') { $null = $CostEngine.IngestScopeFile($f.Path, $f.Job.Dimension) }
            else {
                $st = $CostEngine.IngestFile($f.Path, [string]$f.Job.SubscriptionId, [string]$f.Job.SubscriptionName, [int]$f.Job.MonthIndex)
                if ($st.BadCost -gt 0) { Add-RunError -Warning -Stage 'Aggregation' -Scope $f.Path -Message "$($st.BadCost) rows had a non-numeric cost and were skipped." }
            }
        }
        catch {
            $f.Job.State = 'Failed'
            Add-RunError -Warning:$f.Job.Optional -Stage 'Aggregation' -Scope $f.Path -Month $f.Job.MonthLabel -Message "Could not parse file: $($_.Exception.Message)"
        }
        $doneBytes += $len
    }
    Write-Progress -Id 3 -Activity 'Aggregating cost data' -Completed
    $CostEngine.FinalizeData()
    Write-Log ("Aggregated {0:N0} rows ({1:N0} kept, {2:N0} filtered, {3:N0} outside the window) into {4:N0} series in {5:N0}s. Currencies: {6}" -f `
            $CostEngine.TotalRows, $CostEngine.KeptRows, $CostEngine.FilteredRows, $CostEngine.OutOfWindowRows, $CostEngine.SeriesCount, $sw.Elapsed.TotalSeconds, ($CostEngine.Currencies -join ', '))
    if ($CostEngine.OutOfWindowRows -gt 0) { $script:Notes.Add("$($CostEngine.OutOfWindowRows) cost rows had dates outside the analysis window and were excluded.") }
}

function New-DataTable {
    param([string]$Name, [System.Collections.Specialized.OrderedDictionary]$Columns, [object[]]$Rows)
    $dt = [System.Data.DataTable]::new($Name)
    foreach ($k in $Columns.Keys) { $null = $dt.Columns.Add($k, [type]$Columns[$k]) }
    foreach ($r in @($Rows)) {
        if ($null -eq $r) { continue }
        $row = $dt.NewRow()
        foreach ($k in $Columns.Keys) {
            $v = Get-PropValue $r $k
            if ($null -eq $v -or ($v -is [string] -and $v -eq '' -and $Columns[$k] -ne [string]) -or ($v -is [double] -and [double]::IsNaN($v))) { $row[$k] = [DBNull]::Value }
            else { $row[$k] = $v }
        }
        $dt.Rows.Add($row)
    }
    return , $dt
}

function Select-TableColumns {
    param([System.Data.DataTable]$Table, [string[]]$Columns, [int]$Top = 0)
    $view = [System.Data.DataView]::new($Table)
    $dt = $view.ToTable($Table.TableName + '_slim', $false, [string[]]@($Columns | Where-Object { $Table.Columns.Contains($_) }))
    if ($Top -gt 0) { while ($dt.Rows.Count -gt $Top) { $dt.Rows.RemoveAt($dt.Rows.Count - 1) } }
    return , $dt
}

function Get-AnalysisTables {
    param($CostEngine)
    $t = [ordered]@{}
    $e = $CostEngine
    foreach ($d in 'Subscription', 'ResourceGroup', 'ManagementGroup', 'ResourceType', 'Service', 'Location') { $t["By$d"] = $e.BuildGroupTable($d, 0) }
    foreach ($tn in $e.TagNames) { $t["ByTag:$tn"] = $e.BuildGroupTable("Tag:$tn", 0) }
    foreach ($d in 'PricingModel', 'ChargeType', 'PublisherType') { if ($e.CanGroupBy($d)) { $t["By$d"] = $e.BuildGroupTable($d, 0) } }
    $t.Forecast = $e.BuildForecastTable($ForecastMonths)
    $t.ForecastStats = $e.LastForecast
    $t.ForecastByType = $e.BuildGroupForecast('ResourceType', 25, $ForecastMonths)
    $t.ForecastBySubscription = $e.BuildGroupForecast('Subscription', 25, $ForecastMonths)
    foreach ($lvl in 'Resource', 'ResourceType', 'Subscription') {
        $t["Increase_$lvl"] = $e.BuildMovers($lvl, $TopN, $true, $RankingMethod)
        $t["Decrease_$lvl"] = $e.BuildMovers($lvl, $TopN, $false, $RankingMethod)
    }
    $t.Anomalies = $e.BuildAnomalies($AnomalyPercent, $AnomalyMinAmount, 10000)
    $t.NewResources = $e.BuildNewOrStopped($true, 0)
    $t.StoppedResources = $e.BuildNewOrStopped($false, 0)
    $t.Orphans = $e.BuildOrphans()
    $t.Payg = $e.BuildPaygComparison()
    if ($e.HasScopeSummary) { $t.Reconciliation = $e.BuildReconciliation(1.0, 1.0) }

    $mt = [System.Collections.Generic.List[object]]::new()
    $usd = $e.GetUsdTotals()
    for ($c = 0; $c -lt $e.Currencies.Count; $c++) {
        $cur = $e.Currencies[$c]
        $tot = $e.GetMonthlyTotals($cur)
        for ($i = 0; $i -lt $e.MonthCount; $i++) {
            $prev = if ($i -gt 0) { $tot[$i - 1] } else { $null }
            $mt.Add([pscustomobject]@{
                    Month = $e.MonthLabels[$i]; Complete = $(if ($i -lt $e.CompleteMonths) { 'Yes' } else { 'Partial' }); Currency = $cur; Cost = [math]::Round($tot[$i], 2)
                    MoMChange = $(if ($null -ne $prev) { [math]::Round($tot[$i] - $prev, 2) } else { $null })
                    MoMChangePct = $(if ($null -ne $prev -and [math]::Abs($prev) -gt 0.005) { ($tot[$i] - $prev) / $prev } else { $null })
                    CostUSD = $(if ($usd -and $c -eq 0) { [math]::Round($usd[$i], 2) } else { $null })
                })
        }
    }
    $t.MonthlyTotals = New-DataTable 'MonthlyTotals' ([ordered]@{ Month = [string]; Complete = [string]; Currency = [string]; Cost = [double]; MoMChange = [double]; MoMChangePct = [double]; CostUSD = [double] }) $mt.ToArray()

    $advisorFile = Join-Path $script:RunDir 'data\inventory\advisor.csv'
    $adv = [System.Collections.Generic.List[object]]::new()
    if (Test-Path -LiteralPath $advisorFile) {
        foreach ($a in (Import-Csv -LiteralPath $advisorFile)) {
            $rid = [string]$a.resourceId
            $cost = if ($rid) { $e.GetResourceCost($rid) } else { $null }
            $annual = 0.0; $monthly = 0.0
            $hasAnnual = [double]::TryParse([string]$a.annualSavings, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$annual)
            $hasMonthly = [double]::TryParse([string]$a.savingsAmount, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$monthly)
            $sub = [string]$a.subscriptionId
            $adv.Add([pscustomobject]@{
                    Problem = $a.problem; Solution = $a.solution; Impact = $a.impact; ImpactedType = $a.impactedField; ImpactedResource = $a.impactedValue
                    SubscriptionName = $e.SubName($sub); EstimatedAnnualSavings = $(if ($hasAnnual) { $annual } elseif ($hasMonthly) { $monthly * 12 } else { $null })
                    SavingsCurrency = $a.savingsCurrency; Term = $a.term; LookbackDays = $a.lookbackPeriod
                    ResourcePeriodCost = $(if ($cost) { [math]::Round($cost[0], 2) } else { $null }); ResourceLastMonthCost = $(if ($cost) { [math]::Round($cost[1], 2) } else { $null })
                    ResourceId = $rid; LastUpdated = $a.lastUpdated
                })
        }
    }
    $sorted = @($adv | Sort-Object { if ($null -eq $_.EstimatedAnnualSavings) { 0 } else { -[double]$_.EstimatedAnnualSavings } })
    $t.Advisor = New-DataTable 'Advisor' ([ordered]@{ Problem = [string]; Solution = [string]; Impact = [string]; ImpactedType = [string]; ImpactedResource = [string]; SubscriptionName = [string]
            EstimatedAnnualSavings = [double]; SavingsCurrency = [string]; Term = [string]; LookbackDays = [string]; ResourcePeriodCost = [double]; ResourceLastMonthCost = [double]; ResourceId = [string]; LastUpdated = [string] }) $sorted
    return $t
}

function Export-AnalysisCsv {
    param($CostEngine, [System.Collections.Specialized.OrderedDictionary]$Tables, [string]$Dir)
    $null = New-Item -ItemType Directory -Path $Dir -Force
    Write-Log 'Writing CSV outputs...'
    $CostEngine.WriteRawCsv((Join-Path $Dir 'CostByResource_Monthly_Wide.csv'))
    $long = $CostEngine.WriteLongCsv((Join-Path $Dir 'CostByResource_Monthly_Long.csv'))
    $CostEngine.WriteAnomaliesCsv((Join-Path $Dir 'Anomalies_All.csv'))
    foreach ($k in $Tables.Keys) {
        $v = $Tables[$k]
        if ($v -isnot [System.Data.DataTable] -or $k -eq 'Anomalies') { continue }
        $name = ($k -replace '[:]', '_') + '.csv'
        [AzCostReport.Csv]::WriteDataTable($v, (Join-Path $Dir $name))
    }
    Write-Log "CSV outputs written to $Dir ($long long-format rows)."
}
#endregion

#region ---------- Excel workbook ----------
function Get-ColLetter {
    param([int]$Number)
    $s = ''
    while ($Number -gt 0) { $m = ($Number - 1) % 26; $s = [char](65 + $m) + $s; $Number = [int][math]::Floor(($Number - $m) / 26) }
    return $s
}

function Get-Sheet {
    param($Package, [string]$Name)
    $ws = $Package.Workbook.Worksheets[$Name]
    if (-not $ws) { $ws = $Package.Workbook.Worksheets.Add($Name) }
    return $ws
}

$script:TableCounter = 0
# Writes a DataTable as a formatted Excel table (literal values only; no formula evaluation).
function Write-SheetTable {
    param($Package, [string]$Sheet, [System.Data.DataTable]$Table, [int]$Row = 1, [int]$Col = 1, [string]$Title, [string]$Subtitle, [string]$Style = 'Medium2', [switch]$NoAutoFit)
    $ws = Get-Sheet $Package $Sheet
    $r = $Row
    if ($Title) { $ws.Cells[$r, $Col].Value = $Title; $ws.Cells[$r, $Col].Style.Font.Bold = $true; $ws.Cells[$r, $Col].Style.Font.Size = 12; $r++ }
    if ($Subtitle) { $ws.Cells[$r, $Col].Value = $Subtitle; $ws.Cells[$r, $Col].Style.Font.Italic = $true; $r++ }
    if ($null -eq $Table -or $Table.Rows.Count -eq 0) {
        $ws.Cells[$r, $Col].Value = '(no data)'; $ws.Cells[$r, $Col].Style.Font.Italic = $true
        return [pscustomobject]@{ NextRow = $r + 2; HeaderRow = $r; LastRow = $r; FirstCol = $Col; LastCol = $Col; Worksheet = $ws }
    }
    $null = $ws.Cells[$r, $Col].LoadFromDataTable($Table, $true)
    $lastRow = $r + $Table.Rows.Count
    $lastCol = $Col + $Table.Columns.Count - 1
    $script:TableCounter++
    $tname = 'tbl{0}_{1}' -f (($Sheet -replace '[^A-Za-z0-9]', '')), $script:TableCounter
    $tbl = $ws.Tables.Add($ws.Cells[$r, $Col, $lastRow, $lastCol], $tname)
    $tbl.TableStyle = [OfficeOpenXml.Table.TableStyles]::$Style
    for ($c = 0; $c -lt $Table.Columns.Count; $c++) {
        $dc = $Table.Columns[$c]
        $rng = $ws.Cells[($r + 1), ($Col + $c), $lastRow, ($Col + $c)]
        if ($dc.DataType -eq [double]) {
            $rng.Style.Numberformat.Format = if ($dc.ColumnName -match '(Pct|Share)$') { '0.0%' } elseif ($dc.ColumnName -eq 'R2') { '0.000' } else { '#,##0.00' }
        }
        elseif ($dc.DataType -in [int], [long]) { $rng.Style.Numberformat.Format = '#,##0' }
    }
    if (-not $NoAutoFit -and $Table.Rows.Count -le 20000) { $ws.Cells[$r, $Col, $lastRow, $lastCol].AutoFitColumns(8, 60) }
    return [pscustomobject]@{ NextRow = $lastRow + 3; HeaderRow = $r; LastRow = $lastRow; FirstCol = $Col; LastCol = $lastCol; Worksheet = $ws }
}

function Add-ChangeFormatting {
    param($Worksheet, $Placement, [System.Data.DataTable]$Table, [string]$ColumnPattern = '^(Δ |TotalChange$|Change$|MoMChange$|FirstToLastChange$)')
    if ($null -eq $Table -or $Table.Rows.Count -eq 0) { return }
    for ($c = 0; $c -lt $Table.Columns.Count; $c++) {
        if ($Table.Columns[$c].ColumnName -notmatch $ColumnPattern) { continue }
        $addr = $Worksheet.Cells[($Placement.HeaderRow + 1), ($Placement.FirstCol + $c), $Placement.LastRow, ($Placement.FirstCol + $c)].Address
        $up = $Worksheet.ConditionalFormatting.AddGreaterThan([OfficeOpenXml.ExcelAddress]::new($addr)); $up.Formula = '0'; $up.Style.Font.Color.Color = [System.Drawing.Color]::FromArgb(192, 0, 0)
        $dn = $Worksheet.ConditionalFormatting.AddLessThan([OfficeOpenXml.ExcelAddress]::new($addr)); $dn.Formula = '0'; $dn.Style.Font.Color.Color = [System.Drawing.Color]::FromArgb(0, 128, 0)
    }
}

function Add-WidePivot {
    param($Package, [string]$Name, $SourceSheet, [string[]]$Rows, [string[]]$Filters, [string[]]$MonthColumns)
    $ws = Get-Sheet $Package $Name
    $ws.Cells['A1'].Value = "$Name (pivot table - refreshes when opened in Excel; source: PivotSource sheet, currency filter available)"
    $ws.Cells['A1'].Style.Font.Bold = $true
    $srcRange = $SourceSheet.Cells[$SourceSheet.Dimension.Address]
    $headers = @(for ($c = 1; $c -le $SourceSheet.Dimension.End.Column; $c++) { [string]$SourceSheet.Cells[1, $c].Value })
    $pageFields = @($Filters | Where-Object { $_ -in $headers })
    # Excel draws report filters in the rows just above the pivot body (one per filter, then a blank row).
    # Keep them below the title (row 1) and a spacer (row 2); otherwise Excel silently refuses to render the pivot.
    $bodyRow = 4 + $pageFields.Count
    $pt = $ws.PivotTables.Add($ws.Cells["A$bodyRow"], $srcRange, ('pt' + ($Name -replace '[^A-Za-z0-9]', '')))
    foreach ($f in $pageFields) { $null = $pt.PageFields.Add($pt.Fields[$f]) }
    foreach ($f in $Rows) { if ($pt.Fields[$f]) { $null = $pt.RowFields.Add($pt.Fields[$f]) } }
    foreach ($m in @($MonthColumns) + 'Total') {
        $df = $pt.DataFields.Add($pt.Fields[$m])
        $df.Function = [OfficeOpenXml.Table.PivotTable.DataFieldFunctions]::Sum
        $df.Name = "$m "
        $df.Format = '#,##0.00'
    }
    $pt.DataOnRows = $false
    $pt.Compact = $true; $pt.Outline = $true
    $pt.RowHeaderCaption = ($Rows -join ' / ')
    $ws.Column(1).Width = 45
    return $pt
}

function Export-CostWorkbook {
    param($CostEngine, [System.Collections.Specialized.OrderedDictionary]$Tables, [string]$Path, [hashtable]$Info)
    Import-Module ImportExcel -MinimumVersion 7.8.0 -ErrorAction Stop
    $e = $CostEngine
    $partial = [System.IO.Path]::ChangeExtension($Path, '.partial.xlsx')
    if (Test-Path -LiteralPath $partial) { Remove-Item -LiteralPath $partial -Force }
    $pkg = Open-ExcelPackage -Path $partial -Create
    $cur = $e.AnalysisCurrency
    $n = $e.CompleteMonths
    $months = @($e.MonthLabels)
    $periodText = if ($n -gt 0) { "$($months[0]) to $($months[$n - 1]) ($n complete months)" } else { 'no complete months' }
    if ($e.MonthCount -gt $n) { $periodText += " + partial $($months[-1])" }
    $m = $e.GetMetrics()
    $fmtMoney = '#,##0.00'
    try {
        # ---------------- Summary ----------------
        Write-Log 'Excel: Summary'
        $ws = Get-Sheet $pkg 'Summary'
        $ws.Cells['A1'].Value = 'Azure Cost Analysis Report'; $ws.Cells['A1'].Style.Font.Size = 18; $ws.Cells['A1'].Style.Font.Bold = $true
        $ws.Cells['A2'].Value = "Period: $periodText | Cost type: $($script:Cfg.CostType) | Analysis currency: $cur | Engine: $($script:Cfg.Engine) | Generated (UTC): $([datetime]::UtcNow.ToString('yyyy-MM-dd HH:mm'))"
        $ws.Cells['A3'].Value = "Run status: $($Info.Status)$(if ($Info.Status -ne 'Completed') { ' - data may be incomplete; see the Errors and RunInfo sheets.' } else { '' })"
        $ws.Cells['A3'].Style.Font.Bold = $true
        if ($Info.Status -ne 'Completed') { $ws.Cells['A3'].Style.Font.Color.SetColor([System.Drawing.Color]::DarkRed) }
        $kpi = [System.Collections.Generic.List[object]]::new()
        $addK = { param($k, $v, $f) $kpi.Add(@($k, $v, $f)) }
        & $addK "Total cost ($n complete months)" $m['TotalCost'] $fmtMoney
        & $addK 'Average monthly cost' $m['AverageMonthly'] $fmtMoney
        if ($n -gt 0) {
            & $addK "First month ($($months[0]))" $m['FirstMonthCost'] $fmtMoney
            & $addK "Last complete month ($($months[$n - 1]))" $m['LastMonthCost'] $fmtMoney
            & $addK 'Change first -> last month' $m['FirstToLastChange'] $fmtMoney
            if (-not [double]::IsNaN($m['FirstToLastChangePct'])) { & $addK 'Change first -> last month (%)' $m['FirstToLastChangePct'] '0.0%' }
            & $addK "Peak month ($($months[[int]$m['PeakMonthIndex']]))" $m['PeakMonthCost'] $fmtMoney
            & $addK "Lowest month ($($months[[int]$m['LowMonthIndex']]))" $m['LowMonthCost'] $fmtMoney
        }
        if ($e.MonthCount -gt $n) { & $addK "Current month to date ($($months[-1]), partial)" $m['PartialMonthCost'] $fmtMoney }
        $fs = $Tables.ForecastStats
        if ($fs) {
            & $addK "Forecast next $ForecastMonths months (linear trend)" $fs.NextPeriodLinear $fmtMoney
            & $addK "Forecast next $ForecastMonths months (run-rate, avg last 3)" $fs.NextPeriodRunRate $fmtMoney
            & $addK 'Trend slope per month' $fs.Slope $fmtMoney
            & $addK 'Trend fit (R²)' $fs.R2 '0.000'
        }
        & $addK 'Subscriptions in scope' @($script:SelectedSubscriptions).Count '#,##0'
        & $addK 'Subscriptions with cost' $m['SubscriptionsWithCost'] '#,##0'
        & $addK 'Resources with cost' $m['ResourcesWithCost'] '#,##0'
        & $addK 'Resource types with cost' $m['ResourceTypes'] '#,##0'
        & $addK 'New resources (cost started in period)' $m['NewResources'] '#,##0'
        & $addK 'Resources whose cost stopped' $m['StoppedResources'] '#,##0'
        if ($m.ContainsKey('Pareto80Count') -and $m['ResourcesWithCost'] -gt 0) { & $addK 'Resources making up 80% of resource cost' ("{0:N0} ({1:P1} of resources)" -f $m['Pareto80Count'], ($m['Pareto80Count'] / $m['ResourcesWithCost'])) $null }
        & $addK 'Non-resource charges (purchases, marketplace, support...)' $m['NonResourceCost'] $fmtMoney
        if (-not [double]::IsNaN($m['CostNotInInventory'])) { & $addK 'Cost of resources no longer present (deleted)' $m['CostNotInInventory'] $fmtMoney }
        foreach ($tn in $e.TagNames) { $v = $m["UntaggedShare:$tn"]; if (-not [double]::IsNaN($v)) { & $addK "Cost share without '$tn' tag" $v '0.0%' } }
        & $addK 'Orphan / idle findings (inventory heuristics)' $m['OrphanCount'] '#,##0'
        & $addK 'Last-month cost of orphan / idle findings' $m['OrphanLastMonthCost'] $fmtMoney
        $advRows = $Tables.Advisor.Rows.Count
        if ($advRows -gt 0) {
            $advSum = ($Tables.Advisor.Rows | ForEach-Object { if ($_['EstimatedAnnualSavings'] -isnot [DBNull]) { [double]$_['EstimatedAnnualSavings'] } } | Measure-Object -Sum).Sum
            & $addK 'Advisor cost recommendations' $advRows '#,##0'
            & $addK 'Advisor estimated annual savings (options may overlap)' $advSum $fmtMoney
        }
        if ($m.ContainsKey('PaygSavings')) { & $addK 'Savings vs pay-as-you-go (commitments/discounts)' $m['PaygSavings'] $fmtMoney }
        if ($e.Currencies.Count -gt 1) { & $addK 'Other currencies (excluded from analysis)' (($e.Currencies | Select-Object -Skip 1) -join ', ') $null }
        if ($Tables.Contains('Reconciliation')) {
            $rec = $Tables.Reconciliation
            $bad = @($rec.Rows | Where-Object { $_['Result'] -ne 'OK' }).Count
            & $addK 'Reconciliation vs scope totals (subscription-months not matching)' ("{0} of {1}" -f $bad, $rec.Rows.Count) $null
        }
        & $addK 'Cost rows processed' $e.TotalRows '#,##0'
        $ws.Cells['A5'].Value = 'Key metrics'; $ws.Cells['A5'].Style.Font.Bold = $true; $ws.Cells['A5'].Style.Font.Size = 12
        $r = 6
        foreach ($k in $kpi) {
            $ws.Cells[$r, 1].Value = [string]$k[0]
            $val = $k[1]
            if ($val -is [string]) { $ws.Cells[$r, 2].Value = $val } else { $ws.Cells[$r, 2].Value = [double]$val }
            if ($k[2]) { $ws.Cells[$r, 2].Style.Numberformat.Format = $k[2] }
            $ws.Cells[$r, 2].Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::Right
            $r++
        }
        $ws.Column(1).Width = 62; $ws.Column(2).Width = 22
        $mtDt = $Tables.MonthlyTotals
        $mtPrimary = $mtDt.Clone(); foreach ($row in $mtDt.Rows) { if ($row['Currency'] -eq $cur) { $mtPrimary.ImportRow($row) } }
        $mtPrimary = Select-TableColumns $mtPrimary @('Month', 'Complete', 'Cost', 'MoMChange', 'MoMChangePct')
        $p = Write-SheetTable $pkg 'Summary' $mtPrimary 5 4 "Monthly cost ($cur)"
        Add-ChangeFormatting $ws $p $mtPrimary
        if ($mtPrimary.Rows.Count -gt 0) {
            $chart = $ws.Drawings.AddChart('MonthlyCost', [OfficeOpenXml.Drawing.Chart.eChartType]::ColumnClustered)
            $s = $chart.Series.Add($ws.Cells[($p.HeaderRow + 1), 6, $p.LastRow, 6], $ws.Cells[($p.HeaderRow + 1), 4, $p.LastRow, 4]); $s.Header = "Cost ($cur)"
            $chart.Title.Text = 'Monthly cost'; $chart.SetPosition(4, 0, 9, 0); $chart.SetSize(760, 340); $chart.Legend.Remove()
        }
        $row = [math]::Max($r + 2, $p.NextRow + 2)
        $slim = @('Total', 'Share', 'FirstToLastChange', 'FirstToLastChangePct')
        foreach ($spec in @(
                @('BySubscription', @('SubscriptionName', 'ManagementGroup'), 'Top 10 subscriptions'),
                @('ByResourceGroup', @('SubscriptionName', 'ResourceGroup'), 'Top 10 resource groups'),
                @('ByResourceType', @('ResourceType', 'Resources'), 'Top 10 resource types'),
                @('ByService', @('MeterCategory'), 'Top 10 services (meter category)'),
                @('ByManagementGroup', @('ManagementGroup', 'Subscriptions'), 'Top 10 management groups'))) {
            $dt = Select-TableColumns $Tables[$spec[0]] (@($spec[1]) + $slim) 10
            $p = Write-SheetTable $pkg 'Summary' $dt $row 1 "$($spec[2]) ($cur, $n months)"
            Add-ChangeFormatting $ws $p $dt
            $row = $p.NextRow
        }
        $ws.View.ShowGridLines = $false

        # ---------------- RawData ----------------
        $rawTotal = $e.RawRowCount
        $rawRows = [math]::Min($rawTotal, $MaxExcelRawRows)
        $chunk = 1048575
        $sheetNo = 0
        for ($start = 0; $start -lt [math]::Max(1, $rawRows); $start += $chunk) {
            $sheetNo++
            $name = if ($sheetNo -eq 1) { 'RawData' } else { "RawData_$sheetNo" }
            Write-Log "Excel: $name (rows $start..$([math]::Min($rawRows, $start + $chunk)))"
            $dt = $e.BuildRawTable($start, [math]::Min($chunk, $rawRows - $start))
            $p = Write-SheetTable $pkg $name $dt 1 1 -Style 'Light9' -NoAutoFit
            $p.Worksheet.View.FreezePanes(2, 1)
            for ($c = 1; $c -le $dt.Columns.Count; $c++) { $p.Worksheet.Column($c).Width = if ($dt.Columns[$c - 1].DataType -eq [double]) { 13 } else { 24 } }
            $dt.Dispose()
            if ($rawRows -eq 0) { break }
        }
        if ($rawTotal -gt $rawRows) { $script:Notes.Add("RawData contains the top $rawRows of $rawTotal resource/meter rows by cost; the complete dataset is in output\CostByResource_Monthly_Wide.csv.") }

        # ---------------- Pivot source + pivots ----------------
        Write-Log 'Excel: PivotSource and pivot tables'
        $pivotDt = $e.BuildPivotSource($MaxPivotSourceRows)
        $p = Write-SheetTable $pkg 'PivotSource' $pivotDt 1 1 -Style 'Light9' -NoAutoFit
        $p.Worksheet.View.FreezePanes(2, 1)
        for ($c = 1; $c -le $pivotDt.Columns.Count; $c++) { $p.Worksheet.Column($c).Width = if ($pivotDt.Columns[$c - 1].DataType -eq [double]) { 13 } else { 26 } }
        $script:Notes.Add("PivotSource aggregation level: $($e.PivotLevel).")
        if ($pivotDt.Rows.Count -gt 0) {
            $srcWs = $pkg.Workbook.Worksheets['PivotSource']
            $null = Add-WidePivot $pkg 'BySubscription' $srcWs @('SubscriptionName') @('ManagementGroup', 'Currency') $months
            $null = Add-WidePivot $pkg 'ByResourceGroup' $srcWs @('SubscriptionName', 'ResourceGroup') @('ManagementGroup', 'Currency') $months
            $null = Add-WidePivot $pkg 'ByManagementGroup' $srcWs @('ManagementGroup', 'SubscriptionName') @('Currency') $months
        }

        # ---------------- static breakdown sheets ----------------
        Write-Log 'Excel: breakdown sheets'
        foreach ($spec in @(@('ByResourceType', 'ByResourceType', 'Cost by resource type'), @('ByMeterCategory', 'ByService', 'Cost by service (meter category)'), @('ByLocation', 'ByLocation', 'Cost by location'))) {
            $dt = $Tables[$spec[1]]
            $p = Write-SheetTable $pkg $spec[0] $dt 1 1 "$($spec[2]) ($cur)" 'Share = share of total; FirstToLastChange compares the first and last complete months.'
            Add-ChangeFormatting $p.Worksheet $p $dt
            $p.Worksheet.View.FreezePanes(4, 2)
        }
        $row = 1
        foreach ($tn in $e.TagNames) {
            $dt = $Tables["ByTag:$tn"]
            $p = Write-SheetTable $pkg 'ByTag' $dt $row 1 "Cost by tag '$tn' ($cur)" 'Tag values come from billing data when available (Cost Details), otherwise from current resource tags (Resource Graph).'
            Add-ChangeFormatting $p.Worksheet $p $dt
            $row = $p.NextRow
        }
        $row = 1
        foreach ($d in 'PricingModel', 'ChargeType', 'PublisherType') {
            if (-not $Tables.Contains("By$d")) { continue }
            $p = Write-SheetTable $pkg 'PricingAndCharges' $Tables["By$d"] $row 1 "Cost by $d ($cur)"
            $row = $p.NextRow
        }
        if ($Tables.Payg.Rows.Count -gt 0) { $p = Write-SheetTable $pkg 'PricingAndCharges' $Tables.Payg $row 1 'Pay-as-you-go equivalent vs billed cost (commitment and negotiated savings)'; $row = $p.NextRow }
        if ($row -eq 1) { $w = Get-Sheet $pkg 'PricingAndCharges'; $w.Cells['A1'].Value = 'Pricing model / charge type breakdown not available (requires Cost Details data or a successful scope summary).' }

        # ---------------- optimization ----------------
        $p = Write-SheetTable $pkg 'Optimization' $Tables.Orphans 1 1 'Potential orphaned / idle resources (Resource Graph heuristics)' 'Validate with workload owners before deleting anything. Costs are for the analysis currency.'
        $p = Write-SheetTable $pkg 'Optimization' $Tables.Advisor $p.NextRow 1 'Azure Advisor cost recommendations' 'Savings for alternative options (e.g. reservation terms) can overlap; do not sum blindly.'
        $p = Write-SheetTable $pkg 'NewAndStopped' (Select-TableColumns $Tables.NewResources @($Tables.NewResources.Columns | ForEach-Object ColumnName) 50) 1 1 'Top 50 new resources (cost started during the period), by last-month cost' 'Full lists: output\NewResources.csv and output\StoppedResources.csv'
        $p = Write-SheetTable $pkg 'NewAndStopped' (Select-TableColumns $Tables.StoppedResources @($Tables.StoppedResources.Columns | ForEach-Object ColumnName) 50) $p.NextRow 1 'Top 50 resources whose cost stopped during the period, by period cost'
        $p = Write-SheetTable $pkg 'Anomalies' $Tables.Anomalies 1 1 "Month-over-month anomalies (|change| >= $AnomalyMinAmount and >= $AnomalyPercent%), largest first" ("{0} anomalies found; up to 10,000 shown here, all in output\Anomalies_All.csv." -f $e.AnomalyCount)
        Add-ChangeFormatting $p.Worksheet $p $Tables.Anomalies
        if ($Tables.Contains('Reconciliation')) {
            $p = Write-SheetTable $pkg 'Reconciliation' $Tables.Reconciliation 1 1 'Detail totals vs Cost Management scope totals per subscription and month' 'Small differences can come from data refresh timing; large ones indicate missing or filtered data.'
        }

        # ---------------- subscriptions / run info / errors ----------------
        $jobsBySub = @{}
        foreach ($j in $script:Jobs) { if ($j.SubscriptionId) { if (-not $jobsBySub.ContainsKey($j.SubscriptionId)) { $jobsBySub[$j.SubscriptionId] = [System.Collections.Generic.List[object]]::new() }; $jobsBySub[$j.SubscriptionId].Add($j) } }
        $subRows = foreach ($s in $script:SelectedSubscriptions) {
            $js = if ($jobsBySub.ContainsKey($s.SubscriptionId)) { $jobsBySub[$s.SubscriptionId] } else { @() }
            [pscustomobject]@{ SubscriptionName = $s.SubscriptionName; SubscriptionId = $s.SubscriptionId; State = $s.State; OfferQuotaId = $s.OfferQuotaId; ManagementGroup = $s.ManagementGroup
                ManagementGroupPath = $s.ManagementGroupPath; Source = $s.Source; JobsDone = @($js | Where-Object State -EQ 'Done').Count; JobsFailed = @($js | Where-Object State -EQ 'Failed').Count
                QueryFallbackMonths = @($js | Where-Object { $_.Note -like 'Cost Details unavailable*' }).Count }
        }
        $subDt = New-DataTable 'Subscriptions' ([ordered]@{ SubscriptionName = [string]; SubscriptionId = [string]; State = [string]; OfferQuotaId = [string]; ManagementGroup = [string]; ManagementGroupPath = [string]; Source = [string]; JobsDone = [int]; JobsFailed = [int]; QueryFallbackMonths = [int] }) @($subRows)
        $null = Write-SheetTable $pkg 'Subscriptions' $subDt 1 1 'Subscriptions in scope (scope audit)' $(if ($script:Cfg.Engine -eq 'CostDetails' -and @($script:Cfg.CostDetailsScopes).Count -gt 0) { 'Billing-scope collection: job counts are per billing scope and therefore 0 here.' } else { '' })
        $infoRows = foreach ($k in $Info.RunInfo.Keys) { [pscustomobject]@{ Item = $k; Value = [string]$Info.RunInfo[$k] } }
        $p = Write-SheetTable $pkg 'RunInfo' (New-DataTable 'RunInfo' ([ordered]@{ Item = [string]; Value = [string] }) @($infoRows)) 1 1 'Run information'
        $cav = foreach ($c in $Info.Caveats) { [pscustomobject]@{ Caveat = $c } }
        $null = Write-SheetTable $pkg 'RunInfo' (New-DataTable 'Caveats' ([ordered]@{ Caveat = [string] }) @($cav)) $p.NextRow 1 'Caveats and data notes'
        $p.Worksheet.Column(1).Width = 45; $p.Worksheet.Column(2).Width = 120
        if ($script:RunErrors.Count -gt 0) {
            $errDt = New-DataTable 'Errors' ([ordered]@{ TimeUtc = [string]; Severity = [string]; Stage = [string]; Scope = [string]; Month = [string]; HttpStatus = [int]; Message = [string] }) $script:RunErrors.ToArray()
            $null = Write-SheetTable $pkg 'Errors' $errDt 1 1 'Errors and warnings' -NoAutoFit
            $pkg.Workbook.Worksheets['Errors'].Column(7).Width = 120; $pkg.Workbook.Worksheets['Errors'].Column(4).Width = 50
        }

        # ---------------- TrendForecast (final tab) ----------------
        Write-Log 'Excel: TrendForecast'
        $ws = Get-Sheet $pkg 'TrendForecast'
        $ws.Cells['A1'].Value = "Usage trend and $ForecastMonths-month forecast ($cur)"; $ws.Cells['A1'].Style.Font.Size = 16; $ws.Cells['A1'].Style.Font.Bold = $true
        $ws.Cells['A2'].Value = "Linear least-squares trend on $n complete months with a 95% prediction interval, plus a run-rate (average of the last 3 months). Ranking method for movers: $RankingMethod. Red = cost increase, green = decrease."
        $fc = $Tables.Forecast
        $p = Write-SheetTable $pkg 'TrendForecast' $fc 4 1 'Monthly actuals and forecast'
        if ($fc.Rows.Count -gt 0) {
            $chart = $ws.Drawings.AddChart('Forecast', [OfficeOpenXml.Drawing.Chart.eChartType]::Line)
            $x = $ws.Cells[($p.HeaderRow + 1), 1, $p.LastRow, 1]
            foreach ($col in @(@(3, 'Actual'), @(4, 'Trend'), @(5, 'Linear forecast'), @(6, 'Lower 95%'), @(7, 'Upper 95%'), @(8, 'Run-rate'))) {
                $s = $chart.Series.Add($ws.Cells[($p.HeaderRow + 1), $col[0], $p.LastRow, $col[0]], $x); $s.Header = $col[1]
            }
            $chart.Title.Text = 'Monthly cost: actual vs forecast'; $chart.SetPosition(3, 0, 9, 0); $chart.SetSize(900, 420)
        }
        $row = $p.NextRow
        if ($fs) {
            $statsRows = @(
                [pscustomobject]@{ Statistic = 'Complete months used'; Value = [double]$fs.Points },
                [pscustomobject]@{ Statistic = 'Trend slope per month'; Value = $fs.Slope },
                [pscustomobject]@{ Statistic = 'R² (share of variation explained by the trend)'; Value = $fs.R2 },
                [pscustomobject]@{ Statistic = 'Mean absolute percentage error of the fit (MAPE)'; Value = $fs.Mape },
                [pscustomobject]@{ Statistic = 'Run-rate (average of last 3 months)'; Value = $fs.RunRate },
                [pscustomobject]@{ Statistic = "Next $ForecastMonths months - linear trend"; Value = $fs.NextPeriodLinear },
                [pscustomobject]@{ Statistic = "Next $ForecastMonths months - run-rate"; Value = $fs.NextPeriodRunRate })
            $p = Write-SheetTable $pkg 'TrendForecast' (New-DataTable 'ForecastStats' ([ordered]@{ Statistic = [string]; Value = [double] }) $statsRows) $row 1 'Forecast model statistics' $fs.Note
            $ws.Cells[($p.HeaderRow + 3), 2].Style.Numberformat.Format = '0.000'; $ws.Cells[($p.HeaderRow + 4), 2].Style.Numberformat.Format = '0.0%'; $ws.Cells[($p.HeaderRow + 1), 2].Style.Numberformat.Format = '0'
            $row = $p.NextRow
        }
        $rankText = if ($RankingMethod -eq 'Avg3') { 'average of the last 3 vs first 3 complete months' } else { 'last vs first complete month' }
        foreach ($spec in @(
                @('Increase_Resource', "Top $TopN resources with the largest cost increase"),
                @('Decrease_Resource', "Top $TopN resources with the largest cost reduction"),
                @('Increase_ResourceType', "Top $TopN resource types with the largest cost increase"),
                @('Decrease_ResourceType', "Top $TopN resource types with the largest cost reduction"),
                @('Increase_Subscription', "Top $TopN subscriptions with the largest cost increase"),
                @('Decrease_Subscription', "Top $TopN subscriptions with the largest cost reduction"))) {
            $dt = $Tables[$spec[0]]
            $p = Write-SheetTable $pkg 'TrendForecast' $dt $row 1 $spec[1] "Ranked by $rankText. 'Δ <month>' = change versus the previous month; TotalChange = ranking metric."
            Add-ChangeFormatting $ws $p $dt
            $row = $p.NextRow
        }
        $p = Write-SheetTable $pkg 'TrendForecast' $Tables.ForecastByType $row 1 "Trend by resource type (top 25 by cost) - projected next $ForecastMonths months"
        Add-ChangeFormatting $ws $p $Tables.ForecastByType '^(SlopePerMonth|ProjectedChange)$'
        $p = Write-SheetTable $pkg 'TrendForecast' $Tables.ForecastBySubscription $p.NextRow 1 "Trend by subscription (top 25 by cost) - projected next $ForecastMonths months"
        Add-ChangeFormatting $ws $p $Tables.ForecastBySubscription '^(SlopePerMonth|ProjectedChange)$'

        # ---------------- order ----------------
        $order = @('Summary') + @($pkg.Workbook.Worksheets | Where-Object { $_.Name -like 'RawData*' } | ForEach-Object Name) +
        @('BySubscription', 'ByResourceGroup', 'ByManagementGroup', 'ByResourceType', 'ByMeterCategory', 'ByLocation', 'ByTag', 'PricingAndCharges', 'Optimization', 'NewAndStopped', 'Anomalies', 'Reconciliation', 'Subscriptions', 'RunInfo', 'Errors', 'PivotSource', 'TrendForecast')
        foreach ($name in $order) { if ($pkg.Workbook.Worksheets[$name]) { $pkg.Workbook.Worksheets.MoveToEnd($name) } }
        $pkg.Workbook.Worksheets['Summary'].Select()
        $pkg.Workbook.View.ActiveTab = 0
        $pkg.Workbook.Properties.Title = 'Azure Cost Analysis Report'
        $pkg.Workbook.Properties.Comments = "Generated by Get-AzureCostReport.ps1 v$($script:ScriptVersion)"
        Write-Log 'Excel: saving workbook (this can take several minutes for large datasets)...'
        Close-ExcelPackage $pkg
    }
    catch {
        try { Close-ExcelPackage $pkg -NoSave } catch { Write-Verbose 'Package already closed.' }
        if (Test-Path -LiteralPath $partial) { Remove-Item -LiteralPath $partial -Force -ErrorAction SilentlyContinue }
        throw
    }
    Move-Item -LiteralPath $partial -Destination $Path -Force
    Write-Log "Workbook written: $Path"
}
#endregion

#region ---------- main ----------
function Get-Caveats {
    param($CostEngine)
    $c = [System.Collections.Generic.List[string]]::new()
    $c.Add("Cost type is $($script:Cfg.CostType). AmortizedCost spreads reservation/savings plan purchases over their term and attributes them to the resources that used them; ActualCost shows purchases in the month they were bought.")
    $c.Add('Trends, forecasts, top movers and anomalies use complete months only. A current (partial) month, when included, is shown separately.')
    $c.Add('Cost Management data refreshes about every 4 hours, and the most recent months can still change until invoices are final.')
    $c.Add("Analysis tables use the dominant currency ($($CostEngine.AnalysisCurrency)). Other currencies are kept in RawData/PivotSource/CSV but are not converted or summed with it.")
    $c.Add('Tags come from billing line items when Cost Details is used (as billed), otherwise from current Resource Graph tags. Deleted resources have no current tags; resource-group tags are not inherited unless Cost Management tag inheritance is enabled.')
    $c.Add('Coverage is limited to what the identity can see. Subscription-scope collection only includes subscriptions visible to it; billing-scope collection includes everything billed to that scope.')
    $c.Add('Orphan/idle findings are Resource Graph heuristics and Advisor savings options can overlap. Validate with workload owners before acting.')
    $c.Add('The forecast is a statistical extrapolation (linear least squares with a 95% prediction interval, plus a run-rate). It is not a budget and cannot model seasonality, planned changes or price changes.')
    $c.Add('Resource Graph is eventually consistent. The inventory is a point-in-time snapshot taken at collection time, not at each billing month.')
    $c.Add('Text values from Azure (names, tags) are written to Excel as literal text; CSV text cells starting with = + - @ are prefixed with an apostrophe. Raw Cost Details files are kept exactly as downloaded.')
    foreach ($n in $script:Notes) { $c.Add($n) }
    return $c.ToArray()
}

function Invoke-Main {
    if (@(@($RebuildFromPath, $ResumePath) | Where-Object { $_ }).Count -gt 1) { throw 'Use either -ResumePath or -RebuildFromPath, not both.' }
    $mode = if ($RebuildFromPath) { 'Rebuild' } elseif ($ResumePath) { 'Resume' } else { 'New' }
    $script:Mode = $mode
    $started = [datetime]::UtcNow

    $pf = Invoke-Preflight -Offline:($mode -eq 'Rebuild')
    $pf.Checks | Format-Table -AutoSize -Wrap Check, Status, Detail, Remediation | Out-String -Width 220 | Write-Host
    if ($CheckOnly) {
        Write-Host $(if ($pf.Failed) { 'Preflight FAILED - fix the items marked Fail.' } else { 'Preflight passed. No cost data was collected (-CheckOnly).' })
        $global:LASTEXITCODE = if ($pf.Failed) { 1 } else { 0 }
        return $pf.Checks
    }
    if ($pf.Failed) { throw 'Preflight failed. Fix the items marked Fail above (run with -CheckOnly to re-test).' }

    if ($mode -eq 'New') {
        $base = if ($OutputPath) { $OutputPath } else { $PWD.Path }
        $script:RunDir = Join-Path $base ('AzureCostReport_{0:yyyyMMddTHHmmssZ}' -f $started)
        $null = New-Item -ItemType Directory -Path $script:RunDir -Force
    }
    else {
        $script:RunDir = (Resolve-Path -LiteralPath $(if ($mode -eq 'Rebuild') { $RebuildFromPath } else { $ResumePath })).Path
        if (-not (Test-Path -LiteralPath (Join-Path $script:RunDir 'run.json'))) { throw "No run.json in $($script:RunDir); not a report run folder." }
    }
    $script:LogFile = Join-Path $script:RunDir 'run.log'
    Write-Log "Get-AzureCostReport v$($script:ScriptVersion) - mode $mode - run folder $($script:RunDir)"

    $subsFile = Join-Path $script:RunDir 'subscriptions.csv'
    if ($mode -eq 'New') {
        $defs = Get-MonthWindow
        $selected = @($pf.Selection.Selected)
        $cdScopes = Resolve-CostDetailsScopes $CostDetailsScope
        $eng = $Engine
        if ($eng -eq 'Auto') { $eng = if ($cdScopes.Count -gt 0) { 'CostDetails' } elseif ($selected.Count -le $QueryEngineMaxSubscriptions) { 'Query' } else { 'CostDetails' } }
        if ($eng -eq 'Query' -and $cdScopes.Count -gt 0) { Write-Log -Level WARN '-CostDetailsScope is ignored with -Engine Query.'; $cdScopes = @() }
        if ($eng -eq 'CostDetails') {
            $oldest = [datetime]::UtcNow.Date.AddMonths(-13)
            if ([datetime]::ParseExact($defs[0].Start, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture) -lt $oldest) {
                throw "The Cost Details API only serves data from the last 13 months (on or after $($oldest.ToString('yyyy-MM-dd'))); $($defs[0].Label) starts earlier. Reduce -Months/-EndMonth or use -Engine Query (37-month limit, slower)."
            }
        }
        $filters = Get-FilterSet
        $tags = Get-TagFilterSet
        $plan = Resolve-QueryFilterPlan $filters $tags $QuerySecondaryDimension
        $allowFallback = -not $NoQueryFallback
        if ($plan.Problems.Count -gt 0) {
            if ($eng -eq 'Query') { throw "The requested filters cannot be applied with the Query engine: $($plan.Problems -join '; '). Use -Engine CostDetails or exact filter values." }
            if ($allowFallback -and $cdScopes.Count -eq 0) { $allowFallback = $false; $script:Notes.Add("Cost Details -> Query fallback disabled because $($plan.Problems -join '; ').") }
        }
        $summaryScopes = if ($SkipScopeSummary) { @() } elseif ($SummaryScope) { @($SummaryScope) } elseif ($plan.LocalOnly) { @() } elseif ($eng -eq 'CostDetails' -and $cdScopes.Count -gt 0) { @($cdScopes | Where-Object { Test-BillingScope $_ }) }
        elseif ($ManagementGroupId) { @($ManagementGroupId | ForEach-Object { "/providers/Microsoft.Management/managementGroups/$_" }) }
        else { @("/providers/Microsoft.Management/managementGroups/$($script:Auth.TenantId)") }
        if ($plan.LocalOnly -and -not $SummaryScope -and -not $SkipScopeSummary) { $script:Notes.Add('Reconciliation and scope-level breakdowns were skipped because some filters (wildcards or location) can only be applied locally.') }
        $deniedSummary = @($summaryScopes | Where-Object { $_ -and $script:SummaryAccess[$_.ToLowerInvariant()] -eq 'Denied' })
        if ($deniedSummary.Count -gt 0) {
            $summaryScopes = @($summaryScopes | Where-Object { $_ -notin $deniedSummary })
            $msg = "No Cost Management access at $($deniedSummary -join ', '); reconciliation and pricing/charge breakdowns from that scope were skipped (cost data is not affected). Grant Cost Management Reader there, or use -SummaryScope / -SkipScopeSummary."
            Add-RunError -Warning -Stage 'Summary scope' -Scope ($deniedSummary -join ', ') -HttpStatus 401 -Message $msg
            $script:Notes.Add($msg)
        }
        $restrict = -not ($eng -eq 'CostDetails' -and $cdScopes.Count -gt 0 -and -not $SubscriptionId -and -not $ManagementGroupId)
        $script:Cfg = [pscustomobject]@{
            CostType = $CostType; MonthDefs = $defs; Engine = $eng; CostDetailsScopes = $(if ($eng -eq 'CostDetails') { @($cdScopes) } else { @() })
            SummaryScopes = @($summaryScopes); SummaryDims = $(if ($eng -eq 'Query') { @('ChargeType', 'PricingModel', 'PublisherType') } else { @('ChargeType') })
            SecondaryDim = $plan.Secondary; AllowFallback = $allowFallback; RestrictSubscriptions = $restrict; Filters = $filters; Tag = $tags
            TagName = @($TagName | Where-Object { $_ }); ExcludeSubscriptionId = @($ExcludeSubscriptionId | Where-Object { $_ }); TenantId = $script:Auth.TenantId
        }
        $all = @($pf.Visible)
        $visibleIds = @($all | ForEach-Object { $_.SubscriptionId })
        foreach ($s in $selected) { if ($s.SubscriptionId -notin $visibleIds) { $all += $s } }
        $all | Select-Object SubscriptionId, SubscriptionName, State, OfferQuotaId, ManagementGroup, ManagementGroupPath, Selected, Source | Export-Csv -LiteralPath $subsFile -NoTypeInformation -Encoding utf8
        $bound = [ordered]@{}; foreach ($k in $PSBoundParameters.Keys) { $bound[$k] = ($PSBoundParameters[$k] | Out-String).Trim() }
        $script:RunState = [ordered]@{ ScriptVersion = $script:ScriptVersion; Status = 'Collecting'; CreatedUtc = $started.ToString('o'); UpdatedUtc = $null; Account = $script:Auth.Account; AuthMode = $script:Auth.Mode; ResourceManagerUrl = $script:ArmUrl; Config = $script:Cfg; Parameters = $bound; Stats = $null }
        Write-Log ("Scope: {0} subscriptions selected; engine {1}; months {2}..{3}; summary scopes: {4}" -f $selected.Count, $eng, $defs[0].Label, $defs[-1].Label, $(if ($summaryScopes) { $summaryScopes -join ', ' } else { 'none' }))
        if ($eng -eq 'CostDetails' -and -not $CostDetailsScope -and $selected.Count -gt 100) {
            Write-Log -Level WARN "Per-subscription Cost Details for $($selected.Count) subscriptions means $($selected.Count * $defs.Count) report jobs. Billing scope (-CostDetailsScope) is much faster; see README."
        }
    }
    else {
        $state = Get-Content -LiteralPath (Join-Path $script:RunDir 'run.json') -Raw | ConvertFrom-Json -AsHashtable
        $script:RunState = [ordered]@{}; foreach ($k in $state.Keys) { $script:RunState[$k] = $state[$k] }
        $script:Cfg = [pscustomobject]$state.Config
        foreach ($k in 'CostDetailsScopes', 'SummaryScopes', 'SummaryDims', 'TagName', 'ExcludeSubscriptionId') { $script:Cfg.$k = @($script:Cfg.$k | Where-Object { $_ }) }
        $script:Cfg.MonthDefs = @($script:Cfg.MonthDefs)
        if ($state.ResourceManagerUrl) { $script:ArmUrl = $state.ResourceManagerUrl }
        Write-Log "Restored configuration from run.json (engine $($script:Cfg.Engine), $(@($script:Cfg.MonthDefs).Count) months). Scope, filter and time parameters of this invocation are ignored; analysis and output parameters apply."
    }
    $script:AllSubscriptions = @(Import-Csv -LiteralPath $subsFile | ForEach-Object { $_.Selected = ($_.Selected -eq 'True'); $_ })
    $script:SelectedSubscriptions = @($script:AllSubscriptions | Where-Object Selected)

    $script:Jobs = New-JobList $script:SelectedSubscriptions
    if ($mode -ne 'Rebuild') {
        Save-RunState 'Collecting'
        Invoke-CollectionScheduler $script:Jobs
    }

    $ce = New-CostEngineInstance
    $invDir = Join-Path $script:RunDir 'data\inventory'
    $null = New-Item -ItemType Directory -Path $invDir -Force
    $invFile = Join-Path $invDir 'resources.csv'
    $invSubs = [string[]]@($script:SelectedSubscriptions | Where-Object { $_.Source -eq 'ResourceGraph' } | ForEach-Object SubscriptionId)
    if (-not $SkipInventory) {
        if (Test-Path -LiteralPath "$invFile.done") { $n = $ce.LoadInventoryCsv($invFile); Write-Log "Inventory loaded from previous collection: $n resources." }
        elseif ($mode -ne 'Rebuild' -and $invSubs.Count -gt 0) {
            Save-RunState 'Inventory'
            try { $null = Invoke-InventoryCollection -CostEngine $ce -SubscriptionIds $invSubs -OutFile $invFile }
            catch { Add-RunError -Warning -Stage 'Inventory' -Scope 'Resource Graph' -Message "Inventory collection failed; reports will lack SKU/tags/existence data: $($_.Exception.Message)"; $ce.InventoryLoaded = $false }
        }
    }
    $advFile = Join-Path $invDir 'advisor.csv'
    if (-not $SkipAdvisor -and $mode -ne 'Rebuild' -and -not (Test-Path -LiteralPath $advFile) -and $invSubs.Count -gt 0) {
        try { $null = Invoke-AdvisorCollection -SubscriptionIds $invSubs -OutFile $advFile }
        catch { Add-RunError -Warning -Stage 'Advisor' -Scope 'Resource Graph' -Message $_.Exception.Message }
    }

    if ($mode -ne 'Rebuild') { Save-RunState 'Aggregating' }
    Invoke-Aggregation $ce $script:Jobs
    $tables = Get-AnalysisTables $ce
    $outDir = Join-Path $script:RunDir 'output'
    Export-AnalysisCsv $ce $tables $outDir

    $failedRequired = @($script:Jobs | Where-Object { $_.State -eq 'Failed' -and -not $_.Optional })
    $failedOptional = @($script:Jobs | Where-Object { $_.State -eq 'Failed' -and $_.Optional })
    $status = if ($failedRequired.Count -gt 0) { 'Partial' } else { 'Completed' }
    if ($failedOptional.Count -gt 0) { $script:Notes.Add("$($failedOptional.Count) optional scope-summary queries failed (reconciliation/breakdowns may be incomplete).") }
    $script:Jobs | Select-Object Id, Kind, Scope, SubscriptionId, MonthLabel, Dimension, State, Pages, Rows, Bytes, Attempts, Resubmits, HttpStatus, Error, Note, StartedUtc, CompletedUtc |
        Export-Csv -LiteralPath (Join-Path $outDir 'CollectionJobs.csv') -NoTypeInformation -Encoding utf8
    if ($script:RunErrors.Count -gt 0) { $script:RunErrors | Export-Csv -LiteralPath (Join-Path $outDir 'Errors.csv') -NoTypeInformation -Encoding utf8 }

    $defs = @($script:Cfg.MonthDefs)
    $finished = [datetime]::UtcNow
    $runInfo = [ordered]@{
        'Script version' = $script:ScriptVersion; 'Mode' = $mode; 'Run status' = $status; 'Run folder' = $script:RunDir
        'Tenant' = $script:Cfg.TenantId; 'Identity' = "$($script:RunState.Account) ($($script:RunState.AuthMode))"
        'Engine' = $script:Cfg.Engine; 'Cost type' = $script:Cfg.CostType; 'Months' = "$($defs[0].Label) .. $($defs[-1].Label) ($(@($defs | Where-Object Complete).Count) complete)"
        'Cost Details scopes' = (@($script:Cfg.CostDetailsScopes) -join '; '); 'Scope summary scopes' = (@($script:Cfg.SummaryScopes) -join '; ')
        'Subscriptions selected' = $script:SelectedSubscriptions.Count; 'Subscriptions visible' = @($script:AllSubscriptions | Where-Object Source -EQ 'ResourceGraph').Count
        'Restricted to selected subscriptions' = $script:Cfg.RestrictSubscriptions
        'Filters' = (($script:Cfg.Filters.Keys | Where-Object { @($script:Cfg.Filters[$_]).Count -gt 0 } | ForEach-Object { "$_=$(@($script:Cfg.Filters[$_]) -join '|')" }) -join '; ')
        'Tag filters' = (($script:Cfg.Tag.Keys | ForEach-Object { "$_=$(@($script:Cfg.Tag[$_]) -join '|')" }) -join '; ')
        'Tag columns' = (@($script:Cfg.TagName) -join ', ')
        'Collection jobs' = "$($script:Jobs.Count) total, $(@($script:Jobs | Where-Object State -EQ 'Done').Count) done, $($failedRequired.Count) failed, $($failedOptional.Count) optional failed"
        'API calls / throttled / retries (this session)' = "$($script:Stats.ApiCalls) / $($script:Stats.Throttled) / $($script:Stats.Retries)"
        'QPU used (this session, Query API)' = [math]::Round($script:Stats.QpuUsed, 1); 'Downloaded (this session)' = ('{0:N1} MB' -f ($script:Stats.BytesDownloaded / 1MB))
        'Cost rows processed / kept / filtered / outside window' = "$($ce.TotalRows) / $($ce.KeptRows) / $($ce.FilteredRows) / $($ce.OutOfWindowRows)"
        'Resource inventory rows' = $ce.InventoryCount; 'Analysis currency' = $ce.AnalysisCurrency; 'All currencies' = ($ce.Currencies -join ', ')
        'Ranking method' = $RankingMethod; 'Anomaly thresholds' = "$AnomalyPercent% and $AnomalyMinAmount"; 'Forecast horizon (months)' = $ForecastMonths
        'Started (UTC)' = $started.ToString('yyyy-MM-dd HH:mm:ss'); 'Finished (UTC)' = $finished.ToString('yyyy-MM-dd HH:mm:ss'); 'Duration' = ($finished - $started).ToString('hh\:mm\:ss')
    }
    $workbook = $null
    if (-not $SkipExcel) {
        Save-RunState 'Writing workbook'
        $workbook = Join-Path $script:RunDir ('AzureCostReport_{0:yyyyMMddTHHmmssZ}.xlsx' -f $finished)
        $caveats = Get-Caveats $ce
        Export-CostWorkbook -CostEngine $ce -Tables $tables -Path $workbook -Info @{ Status = $status; RunInfo = $runInfo; Caveats = $caveats }
    }
    Save-RunState $status
    Write-Log "Run $status. Outputs: $outDir$(if ($workbook) { " ; workbook: $workbook" })"
    if ($status -eq 'Partial') { Write-Log -Level WARN "$($failedRequired.Count) collection jobs failed. Re-run with -ResumePath '$($script:RunDir)' to retry only the missing pieces." }
    return [pscustomobject]@{ Status = $status; RunFolder = $script:RunDir; Workbook = $workbook; OutputFolder = $outDir; FailedJobs = $failedRequired.Count; Warnings = @($script:RunErrors | Where-Object Severity -EQ 'Warning').Count }
}

try {
    Invoke-Main
}
catch {
    Write-Log -Level ERROR "Run failed: $($_.Exception.Message)"
    if ($script:RunState) { try { Save-RunState 'Failed' } catch { Write-Verbose 'Could not save run state.' } }
    throw
}
finally {
    if ($script:RunState -and $script:RunState.Status -in 'Collecting', 'Inventory', 'Aggregating', 'Writing workbook') {
        try { Save-RunState 'Interrupted' } catch { Write-Verbose 'Could not save run state.' }
        Write-Host "Run interrupted. Resume with: .\Get-AzureCostReport.ps1 -ResumePath '$($script:RunDir)'"
    }
    Write-Progress -Id 1 -Activity 'Collecting cost data' -Completed
}
#endregion
