# Offline test suite for Get-AzureCostReport.ps1. Never contacts Azure.
#   pwsh -File .\tests\Invoke-Tests.ps1            # unit + integration (mock ARM server)
#   pwsh -File .\tests\Invoke-Tests.ps1 -UnitOnly
param([switch]$UnitOnly, [switch]$KeepOutput)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$script:Pass = 0; $script:Fail = 0
function Assert-True { param($Condition, [string]$Message) if ($Condition) { $script:Pass++; Write-Host "  PASS  $Message" -ForegroundColor Green } else { $script:Fail++; Write-Host "  FAIL  $Message" -ForegroundColor Red } }
function Assert-Close { param([double]$Actual, [double]$Expected, [string]$Message, [double]$Tolerance = 0.05) Assert-True ([math]::Abs($Actual - $Expected) -le $Tolerance) "$Message (actual $Actual, expected $Expected)" }

. (Join-Path $PSScriptRoot 'MockData.ps1')
if (-not ('AzCostReport.CostEngine' -as [type])) { Add-Type -TypeDefinition (Get-Content -Raw (Join-Path $root 'CostReportEngine.cs')) -Language CSharp -IgnoreWarnings }
$tmpRoot = Join-Path ([System.IO.Path]::GetTempPath()) ("azcost_tests_" + [guid]::NewGuid().ToString('N').Substring(0, 8))
$null = New-Item -ItemType Directory -Path $tmpRoot -Force

#region unit tests
Write-Host "`n== Unit tests: engine ==" -ForegroundColor Cyan
$csvPath = Join-Path $tmpRoot 'unit.csv'
@(
    'SubscriptionId,SubscriptionName,Date,ResourceId,ResourceGroup,ResourceLocation,MeterCategory,CostInBillingCurrency,BillingCurrencyCode,PricingModel,ChargeType,PublisherType,Tags'
    'S1,Sub One,01/05/2026,/subscriptions/S1/resourceGroups/RG1/providers/Microsoft.Compute/virtualMachines/VM1,rg1,EastUS,Virtual Machines,10.5,USD,OnDemand,Usage,Azure,"""env"": ""prod"",""Owner"": ""a,b"""'
    'S1,Sub One,2026-02-10,/subscriptions/S1/resourceGroups/RG1/providers/Microsoft.Compute/virtualMachines/VM1,rg1,EastUS,Virtual Machines,20,USD,OnDemand,Usage,Azure,"{""Env"":""prod""}"'
    ''
    'S1,Sub One,20260310,/subscriptions/S1/resourceGroups/RG1/providers/Microsoft.Sql/servers/s1/databases/db1,rg1,EastUS,SQL Database,1.5E+1,USD,Reservation,Usage,Azure,'
    'S1,Sub One,03/15/2026,,rg1,,Marketplace,"7",USD,OnDemand,Purchase,Marketplace,'
    'S2,Sub Two,03/01/2026,/subscriptions/S2/resourceGroups/RG2/providers/Microsoft.Storage/storageAccounts/st1,rg2,WestEurope,Storage,"3",EUR,OnDemand,Usage,Azure,"""env"": ""dev"""'
    'S1,Sub One,03/01/2025,/subscriptions/S1/resourceGroups/RG1/providers/Microsoft.Compute/virtualMachines/VM1,rg1,EastUS,Virtual Machines,999,USD,OnDemand,Usage,Azure,'
    "S1,Sub One,03/02/2026,/subscriptions/S1/resourceGroups/RG1/providers/Microsoft.Compute/virtualMachines/VM1,rg1,EastUS,""Virtual`r`nMachines"",abc,USD,OnDemand,Usage,Azure,"
) | Set-Content -LiteralPath $csvPath -Encoding utf8
$e = [AzCostReport.CostEngine]::new(2026, 1, 3, 3, [string[]]@('Env', 'Owner'))
$st = $e.IngestFile($csvPath, '', '', 0)
Assert-True ($st.Rows -eq 7) "CSV reader handles quotes, embedded newlines and blank lines (rows=$($st.Rows))"
Assert-True ($st.OutOfWindow -eq 1) 'Rows outside the month window are excluded'
Assert-True ($st.BadCost -eq 1) 'Non-numeric cost rows are counted and skipped'
$e.FinalizeData()
Assert-True ($e.AnalysisCurrency -eq 'USD') 'Dominant currency selected for analysis'
$t = $e.GetMonthlyTotals('USD')
Assert-Close $t[0] 10.5 'Jan total (MM/dd/yyyy date)'
Assert-Close $t[1] 20 'Feb total (yyyy-MM-dd date)'
Assert-Close $t[2] 22 'Mar total (yyyyMMdd date, scientific notation, non-resource row)'
$bt = $e.BuildGroupTable('Tag:Env', 0)
Assert-True (@($bt.Rows | Where-Object { $_['Env'] -eq 'prod' }).Count -eq 1) 'EA and MCA tag formats parsed case-insensitively'
$own = $e.BuildGroupTable('Tag:Owner', 0)
Assert-True (@($own.Rows | Where-Object { $_['Owner'] -eq 'a,b' }).Count -eq 1) 'Tag values with commas preserved'
$types = $e.BuildGroupTable('ResourceType', 0)
Assert-True (@($types.Rows | Where-Object { $_['ResourceType'] -eq 'microsoft.sql/servers/databases' }).Count -eq 1) 'Nested resource type derived from resource ID'
Assert-True (@($types.Rows | Where-Object { $_['ResourceType'] -eq '(non-resource charges)' }).Count -eq 1) 'Charges without resource ID kept as non-resource charges'
$pm = $e.BuildGroupTable('PricingModel', 0)
Assert-True (@($pm.Rows | Where-Object { $_['PricingModel'] -eq 'Reservation' }).Count -eq 1) 'Pricing model breakdown from line items'

$e2 = [AzCostReport.CostEngine]::new(2026, 1, 3, 3, [string[]]@('Env'))
$e2.SetFilter('ResourceType', [string[]]@('microsoft.compute/*'))
$e2.AddTagFilter('env', [string[]]@('prod'))
$null = $e2.IngestFile($csvPath, '', '', 0)
$e2.FinalizeData()
$t2 = $e2.GetMonthlyTotals('USD')
Assert-Close ($t2[0] + $t2[1] + $t2[2]) 30.5 'Wildcard resource-type filter + tag filter applied locally'

$qp = Join-Path $tmpRoot 'page.csv'
$json = '{"properties":{"nextLink":"https://x/next","columns":[{"name":"Cost","type":"Number"},{"name":"UsageDate","type":"Number"},{"name":"ResourceId","type":"String"},{"name":"Currency","type":"String"}],"rows":[[1.25,20260105,"/subscriptions/s/resourcegroups/r/providers/a.b/c/d","USD"],[2,20260201,null,"USD"]]}}'
$w = [System.IO.StreamWriter]::new($qp)
$res = [AzCostReport.QueryPage]::Convert($json, $w, $true); $w.Dispose()
$lines = Get-Content -LiteralPath $qp
Assert-True ($res.Rows -eq 2 -and $res.NextLink -eq 'https://x/next') 'Query page conversion returns rows and nextLink'
Assert-True ($lines[0] -eq 'Cost,Date,ResourceId,Currency' -and $lines[1] -like '1.25,2026-01-05,*') 'Query columns mapped by name; UsageDate normalized'
$bad = $false; try { $w = [System.IO.StreamWriter]::new($qp); [AzCostReport.QueryPage]::Convert('{"properties":{"rows":[]}}', $w, $true) } catch { $bad = $true } finally { $w.Dispose() }
Assert-True $bad 'Malformed Query response rejected instead of returning empty data'

$fitted = $null; $fc = $null; $lo = $null; $hi = $null
$fs = [AzCostReport.CostEngine]::Fit([double[]]@(100, 110, 120, 130, 140, 150), 3, [ref]$fitted, [ref]$fc, [ref]$lo, [ref]$hi)
Assert-Close $fs.Slope 10 'Linear forecast slope'
Assert-Close $fs.R2 1 'Linear forecast R² for a perfect line' 0.0001
Assert-Close $fc[0] 160 'Linear forecast next value'
Assert-Close $fs.RunRate 140 'Run-rate (average of the last 3 months)'

$r = [AzCostReport.HttpResult]::new(); $r.Status = 429
$r.Headers['x-ms-ratelimit-microsoft.costmanagement-qpu-retry-after'] = '7'; $r.Headers['Retry-After'] = '3'
Assert-True ($r.GetRetryAfterSeconds() -eq 7 -and $r.IsTenantWideThrottle()) 'Longest retry-after wins; QPU throttle is tenant-wide'
$r2 = [AzCostReport.HttpResult]::new(); $r2.Status = 429; $r2.Headers['x-ms-ratelimit-microsoft.costmanagement-entity-retry-after'] = '4'
Assert-True (-not $r2.IsTenantWideThrottle()) 'Entity (scope) throttle is not tenant-wide'

Write-Host "`n== Unit tests: aggregation progress ==" -ForegroundColor Cyan
& {
    $tokens = $null; $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'Get-AzureCostReport.ps1'), [ref]$tokens, [ref]$parseErrors)
    $aggregation = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Invoke-Aggregation' }, $true)
    $progress = $aggregation.Find({ param($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq 'Write-Progress' }, $true)
    $parameter = $progress.Find({ param($node) $node -is [System.Management.Automation.Language.CommandParameterAst] -and $node.ParameterName -eq 'PercentComplete' }, $true)
    $index = $progress.CommandElements.IndexOf($parameter)
    $calculateProgress = [scriptblock]::Create($progress.CommandElements[$index + 1].Extent.Text)
    $cases = @(
        @{ Total = 0; Done = 0; Expected = 0 }
        @{ Total = 100; Done = 25; Expected = 25 }
        @{ Total = 2147483648L; Done = 1073741824L; Expected = 50 }
        @{ Total = 51229284163L; Done = 0L; Expected = 0 }
        @{ Total = 51229284163L; Done = 25614642081L; Expected = 50 }
        @{ Total = 51229284163L; Done = 51229284163L; Expected = 100 }
        @{ Total = 51229284163L; Done = 51229284164L; Expected = 100 }
    )
    $ProgressPreference = 'SilentlyContinue'
    foreach ($case in $cases) {
        $totalBytes = $case.Total; $doneBytes = $case.Done
        $actual = & $calculateProgress
        Assert-Close $actual $case.Expected "Aggregation progress for $doneBytes of $totalBytes bytes" 0.000001
        Write-Progress -Id 3 -Activity 'Aggregation progress regression test' -PercentComplete $actual
    }
    Write-Progress -Id 3 -Activity 'Aggregation progress regression test' -Completed
}

Write-Host "`n== Unit tests: scheduler throttling ==" -ForegroundColor Cyan
& {
    $tokens = $null; $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'Get-AzureCostReport.ps1'), [ref]$tokens, [ref]$parseErrors)
    Assert-True ($parseErrors.Count -eq 0) 'Report script parses successfully'
    $names = @('Get-RetryDelaySeconds', 'Set-JobRetry', 'Set-JobFailed', 'New-CollectionJob',
        'Test-ScopeSlot', 'Register-ScopeCall', 'Invoke-TryStartJob', 'Complete-CostDetailsCall', 'Test-PermissionDenied')
    foreach ($fn in $ast.FindAll({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        if ($fn.Name -in $names) { . ([scriptblock]::Create($fn.Extent.Text)) }
    }
    function Write-Log { param($Message, $Level) }
    function Add-RunError { param($Stage, $Scope, $Month, $HttpStatus, $Message, [switch]$Warning) $script:TestRunErrors.Add($Message) }
    function Start-ApiCall { param($Job, $Method, $Url, $Body, $Inflight) $script:TestApiCalls++ }
    $script:Stats = @{ Retries = 0; Throttled = 0 }
    $script:PauseUntil = @{ Query = [datetime]::MinValue; CostDetails = [datetime]::MinValue }
    $script:ScopePauseUntil = @{}; $script:ScopeCalls = @{}; $script:DeniedScopes = @{}
    $script:Cfg = @{ CostType = 'AmortizedCost' }
    $script:TestRunErrors = [System.Collections.Generic.List[string]]::new()
    $script:TestApiCalls = 0
    $MaxRetries = 8; $MaxConcurrency = 8; $MaxConcurrentReports = 12; $MaxReportsPerScope = 2
    $MaxCallsPerScopePerMinute = 2
    $throttle = [AzCostReport.HttpResult]::new(); $throttle.Status = 429
    $throttle.Headers['Retry-After'] = '6'
    $delay = Get-RetryDelaySeconds $throttle 4
    Assert-True ($delay -ge 40 -and $delay -le 43) 'Short Retry-After does not suppress exponential backoff'
    $throttle.Headers['Retry-After'] = '600'
    $delay = Get-RetryDelaySeconds $throttle 8
    Assert-True ($delay -ge 600 -and $delay -le 603) 'Server Retry-After above the backoff cap is honoured'
    $throttle.Headers['Retry-After'] = '6'
    $job = New-CollectionJob @{ Id = 'test'; Kind = 'CostDetails'; State = 'Submit'; ScopeKey = 's1'; Scope = '/subscriptions/s1' }
    Set-JobRetry $job $throttle 'CostDetails'
    Assert-True ($job.Attempts -eq 1 -and $script:ScopePauseUntil['CostDetails|s1'] -gt [datetime]::UtcNow) '429 schedules a retry and pauses the affected scope'
    $peer = New-CollectionJob @{ State = 'Submit'; ScopeKey = 's1' }
    $c = @{ Now = [datetime]::UtcNow; Api = 0; Open = 0; PerScope = @{} }
    Assert-True ((Invoke-TryStartJob $peer $c $null) -eq 'blocked-scope') 'Sibling report submissions obey the scope cooldown'
    $peer.State = 'Poll'
    Assert-True ((Invoke-TryStartJob $peer $c $null) -eq 'blocked-scope') 'Sibling report polls obey the scope cooldown'
    $peer.State = 'Ready'
    $c.Api = $MaxConcurrency
    Assert-True ((Invoke-TryStartJob $peer $c $null) -eq 'blocked-global') 'Cost Details scope cooldown does not pause the Query API'
    $c.Api = 0
    $other = New-CollectionJob @{ State = 'Submit'; ScopeKey = 's2'; Scope = '/subscriptions/s2' }
    Assert-True ((Invoke-TryStartJob $other $c $null) -eq 'started') 'Scope throttle does not block another subscription'
    $null = Invoke-TryStartJob $other $c $null
    Assert-True ((Invoke-TryStartJob $other $c $null) -eq 'blocked-scope' -and $script:TestApiCalls -eq 2) 'Cost Details submissions obey the per-scope per-minute limit'
    $script:ScopeCalls['s2'].Clear()
    $script:ScopeCalls['s2'].Enqueue([datetime]::UtcNow.AddSeconds(-61))
    Assert-True (Test-ScopeSlot 's2') 'Expired submission rate-limit entries release their slots'
    $job.Attempts = $MaxRetries
    Set-JobRetry $job $throttle 'CostDetails'
    Assert-True ($job.State -eq 'Failed' -and $script:TestRunErrors.Count -eq 1 -and $script:ScopePauseUntil['CostDetails|s1'] -gt [datetime]::UtcNow.AddSeconds(299)) 'Exhausted retries report failure and still protect sibling jobs with a cooldown'
    $throttle.Headers['x-ms-ratelimit-microsoft.costmanagement-qpu-retry-after'] = '7'
    $job = New-CollectionJob @{ State = 'Ready'; ScopeKey = 's3' }
    Set-JobRetry $job $throttle 'Query'
    Assert-True ($script:PauseUntil.Query -gt [datetime]::UtcNow -and $script:PauseUntil.CostDetails -eq [datetime]::MinValue) 'Tenant-wide throttle pauses only the affected API'
    $ok = [AzCostReport.HttpResult]::new(); $ok.Status = 202; $ok.Headers['Retry-After'] = '600'
    $poll = New-CollectionJob @{ State = 'Poll'; Attempts = 7 }
    Complete-CostDetailsCall $poll $ok
    Assert-True ($poll.Attempts -eq 0 -and $poll.Polls -eq 1) 'Successful poll resets the consecutive failure count'
    Assert-True ($poll.NotBefore -gt [datetime]::UtcNow.AddSeconds(599)) 'Polling does not truncate a long server Retry-After'
}
#endregion

if ($UnitOnly) { Write-Host "`nUnit tests: $script:Pass passed, $script:Fail failed"; if (-not $KeepOutput) { Remove-Item -Recurse -Force $tmpRoot }; exit [int]($script:Fail -gt 0) }

#region integration tests
Write-Host "`n== Integration tests: mock ARM server ==" -ForegroundColor Cyan
$script = Join-Path $root 'Get-AzureCostReport.ps1'
$now = [datetime]::UtcNow
$cur = [datetime]::new($now.Year, $now.Month, 1)
$windowStart = $cur.AddMonths(-3).ToString('yyyy-MM')
$monthLabels = 0..2 | ForEach-Object { $cur.AddMonths(-3 + $_).ToString('yyyy-MM') }
$expected = 0..2 | ForEach-Object { Get-MockExpectedTotal $_ }
$failFlag = Join-Path $tmpRoot 'fail.flag'
$mockLog = Join-Path $tmpRoot 'mock.log'
$ready = $false
# Ephemeral ranges are often reserved by Hyper-V/WinNAT on Windows; try a few ports in 20000-29999.
for ($attempt = 0; $attempt -lt 6 -and -not $ready; $attempt++) {
    $port = Get-Random -Minimum 20000 -Maximum 29999
    $mockArgs = '-NoProfile -File "{0}" -Port {1} -WindowStart {2} -FailFlag "{3}" -LogPath "{4}"' -f (Join-Path $PSScriptRoot 'MockArmServer.ps1'), $port, $windowStart, $failFlag, $mockLog
    $mock = Start-Process pwsh -ArgumentList $mockArgs -PassThru -WindowStyle Hidden
    $arm = "http://localhost:$port"
    for ($i = 0; $i -lt 40 -and -not $ready -and -not $mock.HasExited; $i++) { Start-Sleep -Milliseconds 500; try { $null = Invoke-RestMethod "$arm/providers/Microsoft.Billing/billingAccounts" -TimeoutSec 2; $ready = $true } catch { } }
    if (-not $ready -and -not $mock.HasExited) { Stop-Process -Id $mock.Id -Force -ErrorAction SilentlyContinue }
}
if (-not $ready) { throw 'Mock server did not start.' }
$oldPath = $env:PATH
$env:PATH = (Join-Path $PSScriptRoot 'fakeaz') + [IO.Path]::PathSeparator + $env:PATH
$common = @('-AuthMode', 'AzCli', '-ResourceManagerUrl', $arm, '-Months', '3', '-MaxCallsPerScopePerMinute', '60', '-MaxRetries', '4')

function Invoke-Report {
    param([string]$Name, [string[]]$Arguments)
    $out = Join-Path $tmpRoot $Name
    $null = New-Item -ItemType Directory -Path $out -Force
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $log = & pwsh -NoProfile -File $script @Arguments -OutputPath $out *>&1 | Out-String
    $code = $LASTEXITCODE
    Set-Content -LiteralPath (Join-Path $tmpRoot "$Name.console.txt") -Value $log
    $run = Get-ChildItem -LiteralPath $out -Directory -Filter 'AzureCostReport_*' | Sort-Object Name | Select-Object -Last 1
    Write-Host ("  ({0} finished in {1:N0}s, exit {2})" -f $Name, $sw.Elapsed.TotalSeconds, $code) -ForegroundColor DarkGray
    return [pscustomobject]@{ Out = $out; Run = $run; Exit = $code; Log = $log }
}

function Test-RunOutputs {
    param($R, [string]$Label, [string]$ExpectStatus = 'Completed', [switch]$ExpectReconciliation, [int[]]$SubIndexes = @(0, 1, 2))
    if (-not $R.Run) { Assert-True $false "$Label produced a run folder. Console:`n$($R.Log)"; return }
    $state = Get-Content -Raw (Join-Path $R.Run.FullName 'run.json') | ConvertFrom-Json
    Assert-True ($state.Status -eq $ExpectStatus) "$Label run status is $ExpectStatus (got $($state.Status))"
    if (-not (Test-Path -LiteralPath (Join-Path $R.Run.FullName 'output\MonthlyTotals.csv'))) { Assert-True $false "$Label produced outputs. Console tail:`n$(($R.Log -split "`n" | Select-Object -Last 15) -join "`n")"; return }
    $mt = Import-Csv (Join-Path $R.Run.FullName 'output\MonthlyTotals.csv') | Where-Object Currency -EQ 'USD'
    for ($k = 0; $k -lt 3; $k++) {
        $row = $mt | Where-Object Month -EQ $monthLabels[$k]
        Assert-Close ([double]$row.Cost) (Get-MockExpectedTotal $k $SubIndexes) "$Label total for $($monthLabels[$k])"
    }
    $inc = Import-Csv (Join-Path $R.Run.FullName 'output\Increase_Resource.csv')
    Assert-True ($inc[0].ResourceName -eq 'db5') "$Label top increase is the spiking resource (got $($inc[0].ResourceName))"
    $deltaCols = @($inc[0].PSObject.Properties.Name | Where-Object { $_ -like 'Δ *' })
    Assert-True ($deltaCols.Count -eq 2) "$Label movers have one change column per month transition"
    $anom = Import-Csv (Join-Path $R.Run.FullName 'output\Anomalies_All.csv')
    Assert-True (@($anom | Where-Object ResourceName -EQ 'db5').Count -ge 1) "$Label anomaly detected for the spike"
    $wide = Get-Content -Raw (Join-Path $R.Run.FullName 'output\CostByResource_Monthly_Wide.csv')
    Assert-True ($wide -match "'=HYPERLINK") "$Label CSV formula-injection defense applied"
    if ($ExpectReconciliation) {
        $rec = Import-Csv (Join-Path $R.Run.FullName 'output\Reconciliation.csv')
        Assert-True ($rec.Count -gt 0 -and @($rec | Where-Object Result -NE 'OK').Count -eq 0) "$Label reconciliation matches scope totals ($(@($rec | Where-Object Result -NE 'OK').Count) mismatches)"
    }
    $xlsx = Get-ChildItem -LiteralPath $R.Run.FullName -Filter '*.xlsx' | Where-Object Name -NotLike '*.partial.xlsx' | Select-Object -First 1
    Assert-True ($null -ne $xlsx) "$Label workbook published"
    if ($xlsx) {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [System.IO.Compression.ZipFile]::OpenRead($xlsx.FullName)
        try {
            $wb = [xml]([System.IO.StreamReader]::new($zip.GetEntry('xl/workbook.xml').Open()).ReadToEnd())
            $names = @($wb.workbook.sheets.sheet | ForEach-Object name)
            foreach ($s in 'Summary', 'RawData', 'BySubscription', 'ByResourceGroup', 'ByResourceType', 'ByTag', 'Optimization', 'Anomalies', 'RunInfo', 'PivotSource', 'TrendForecast') { Assert-True ($s -in $names) "$Label workbook has sheet $s" }
            Assert-True ($names[0] -eq 'Summary' -and $names[-1] -eq 'TrendForecast') "$Label Summary is first and TrendForecast is last"
            $pivots = @($zip.Entries | Where-Object FullName -like 'xl/pivotTables/*.xml')
            Assert-True ($pivots.Count -ge 3) "$Label has pivot tables ($($pivots.Count))"
            foreach ($pe in $pivots) {
                $ptXml = [System.IO.StreamReader]::new($pe.Open()).ReadToEnd()
                $locRow = [int]([regex]::Match($ptXml, '<location ref="[A-Z]+(\d+)').Groups[1].Value)
                $pageCount = ([regex]::Matches($ptXml, '<pageField ')).Count
                $firstFilterRow = $locRow - $(if ($pageCount -gt 0) { $pageCount + 1 } else { 0 })
                Assert-True ($firstFilterRow -ge 2) "$Label $($pe.Name): report filters ($pageCount) start at row $firstFilterRow, below the title in row 1"
            }
            $cache = @($zip.Entries | Where-Object FullName -like 'xl/pivotCache/pivotCacheDefinition*.xml') | Select-Object -First 1
            $cacheXml = [System.IO.StreamReader]::new($cache.Open()).ReadToEnd()
            Assert-True ($cacheXml -match 'refreshOnLoad="1"') "$Label pivot caches refresh on open"
            $formulaSheets = @($zip.Entries | Where-Object { $_.FullName -like 'xl/worksheets/sheet*.xml' } | Where-Object { [System.IO.StreamReader]::new($_.Open()).ReadToEnd() -match '<f>|<f ' })
            Assert-True ($formulaSheets.Count -eq 0) "$Label workbook has no formulas (values written literally)"
            $ss = [System.IO.StreamReader]::new($zip.GetEntry('xl/sharedStrings.xml').Open()).ReadToEnd()
            Assert-True ($ss -match '=HYPERLINK') "$Label formula-like tag stored as literal text"
        }
        finally { $zip.Dispose() }
    }
}

function Test-PivotsRenderInExcel {
    # Opens the workbook read-only in a hidden Excel instance (if installed) and checks that every pivot actually renders.
    param([string]$Path, [string]$Label)
    try { $xl = New-Object -ComObject Excel.Application -ErrorAction Stop } catch { Write-Host "  SKIP  $Label Excel rendering check (Excel not installed)" -ForegroundColor Yellow; return }
    $retry = { param($s) for ($i = 0; $i -lt 60; $i++) { try { return & $s } catch { if ($_.Exception.Message -match '0x80010001|0x8001010A|RPC_E_CALL_REJECTED') { Start-Sleep -Milliseconds 500 } else { throw } } }; throw 'Excel stayed busy' }
    try {
        $xl.Visible = $false; $xl.DisplayAlerts = $false
        # Open can be "rejected" while Excel refreshes the pivots on load even though the file did open.
        $wb = $null
        try { $wb = $xl.Workbooks.Open($Path, 0, $true) } catch { Write-Verbose "Open returned: $($_.Exception.Message)" }
        $deadline = [datetime]::UtcNow.AddSeconds(60)
        while ([datetime]::UtcNow -lt $deadline) { try { if ($xl.Ready -and $xl.Workbooks.Count -ge 1) { break } } catch { Write-Verbose 'Excel busy' }; Start-Sleep -Milliseconds 500 }
        if (-not $wb) { $wb = & $retry { $xl.Workbooks.Item(1) } }
        foreach ($n in 'BySubscription', 'ByResourceGroup', 'ByManagementGroup') {
            $ws = & $retry { $wb.Worksheets.Item($n) }
            $pt = & $retry { $ws.PivotTables(1) }
            $rows = & $retry { $pt.TableRange1.Rows.Count }
            $addr = & $retry { $pt.TableRange2.Address() }
            Assert-True ($rows -gt 2 -and $addr -notmatch '^\$A\$1:') "$Label pivot '$n' renders in Excel ($addr, $rows body rows)"
        }
        & $retry { $wb.Close($false) } | Out-Null
    }
    catch { Assert-True $false "$Label Excel rendering check failed: $($_.Exception.Message)" }
    finally { try { $xl.Quit() } catch { }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
}

function Get-MockCallCount { param([string]$Pattern) if (Test-Path -LiteralPath $mockLog) { @(Select-String -LiteralPath $mockLog -Pattern $Pattern).Count } else { 0 } }

try {
    $before = @(Get-ChildItem -LiteralPath $tmpRoot -Recurse -Directory -Filter 'AzureCostReport_*').Count
    $r = Invoke-Report 'checkonly' ($common + '-CheckOnly')
    Assert-True ($r.Log -match 'Preflight passed') 'CheckOnly preflight passes against the mock'
    Assert-True (@(Get-ChildItem -LiteralPath $r.Out -Directory).Count -eq 0) 'CheckOnly creates no run folder'

    # 1. Query engine (QPU limiter, $top fallback, 429 retry, nextLink paging, ARG paging > 1000 rows)
    $r = Invoke-Report 'query' ($common + @('-Engine', 'Query'))
    Test-RunOutputs $r 'Query engine' -ExpectReconciliation
    if ($r.Run) {
        $inv = Get-Content -Raw (Join-Path $r.Run.FullName 'data\inventory\resources.csv.done') | ConvertFrom-Json
        $expectedInv = 0; foreach ($s in 0..2) { for ($i = 0; $i -lt $MockSubs[$s].Count; $i++) { if ($i % 89 -ne 0) { $expectedInv++ } } }
        Assert-True ($inv.Unique -eq $expectedInv -and $inv.Pages -ge 3) "Inventory paged completely ($($inv.Unique) of $expectedInv, $($inv.Pages) pages)"
        $jobs = Import-Csv (Join-Path $r.Run.FullName 'output\CollectionJobs.csv')
        Assert-True (@($jobs | Where-Object { $_.Kind -eq 'Query' -and [int]$_.Pages -ge 2 }).Count -ge 3) 'Query nextLink paging followed (multi-page subscription)'
        Assert-True ((Get-Content -Raw $mockLog) -match '\$top') 'Script tried $top and recovered after it was rejected'
        $qs = Get-Content -Raw (Join-Path $r.Run.FullName 'run.json') | ConvertFrom-Json
        Assert-True ([int]$qs.Stats.Throttled -ge 1 -and [int]$qs.Stats.Retries -ge 1) "Tenant-wide 429 (QPU) throttle was retried (throttled=$($qs.Stats.Throttled), retries=$($qs.Stats.Retries))"
    }

    # 2. Cost Details per subscription with Query fallback for an unsupported subscription
    $r = Invoke-Report 'costdetails-sub' ($common + @('-Engine', 'CostDetails'))
    Test-RunOutputs $r 'Cost Details (per subscription)' -ExpectReconciliation
    if ($r.Run) {
        $cdState = Get-Content -Raw (Join-Path $r.Run.FullName 'run.json') | ConvertFrom-Json
        Assert-True ([int]$cdState.Stats.Throttled -ge 1 -and [int]$cdState.Stats.Retries -ge 1) 'Cost Details recovered from HTTP 429 and completed with correct totals'
        $jobs = Import-Csv (Join-Path $r.Run.FullName 'output\CollectionJobs.csv')
        Assert-True (@($jobs | Where-Object { $_.Note -like 'Cost Details unavailable*' }).Count -eq 3) 'Unsupported subscription fell back to the Query API for each month'
        Assert-True (@(Get-ChildItem -Recurse -LiteralPath (Join-Path $r.Run.FullName 'data\costdetails') -Filter 'part_*.csv').Count -eq 12) 'Report blobs downloaded to disk (2 subs x 3 months x 2 blobs)'

        # Corrupt a completed report: rebuild must flag it, resume must re-collect it.
        $victim = Get-ChildItem -Recurse -LiteralPath (Join-Path $r.Run.FullName 'data\costdetails') -Filter 'part_001.csv' | Select-Object -First 1
        Remove-Item -LiteralPath $victim.FullName
        $log = & pwsh -NoProfile -File $script -RebuildFromPath $r.Run.FullName -SkipExcel *>&1 | Out-String
        $st = Get-Content -Raw (Join-Path $r.Run.FullName 'run.json') | ConvertFrom-Json
        Assert-True ($st.Status -eq 'Partial') "Rebuild with a missing report file is flagged Partial (got $($st.Status))"
        $log = & pwsh -NoProfile -File $script @common -ResumePath $r.Run.FullName *>&1 | Out-String
        Set-Content -LiteralPath (Join-Path $tmpRoot 'cd-resume.console.txt') -Value $log
        Assert-True (Test-Path -LiteralPath $victim.FullName) 'Resume re-downloaded the missing report file'
        Test-RunOutputs ([pscustomobject]@{ Run = $r.Run; Log = $log }) 'Cost Details resumed after file loss' -ExpectReconciliation
    }

    # 2b. Input validation: overlapping billing scopes and filters the Query engine cannot honour
    $ovOut = Join-Path $tmpRoot 'overlap'; $null = New-Item -ItemType Directory -Path $ovOut -Force
    $ovLog = & pwsh -NoProfile -Command "& '$script' -AuthMode AzCli -ResourceManagerUrl '$arm' -Months 3 -OutputPath '$ovOut' -CostDetailsScope '$MockBillingAccount','$MockBillingAccount/billingProfiles/abc'" *>&1 | Out-String
    Assert-True ($ovLog -match 'double count') 'Nested billing scopes are rejected (double counting)'
    $r = Invoke-Report 'badfilter' ($common + @('-Engine', 'Query', '-Location', 'eastus', '-MeterCategory', 'Virtual*'))
    Assert-True ($r.Exit -ne 0 -and $r.Log -match 'cannot be applied with the Query engine') 'Query engine rejects filter combinations it cannot apply'

    # 2c. Query 204 (no data) is a successful empty month; location filter applied via the ResourceLocation dimension
    Set-Content -LiteralPath "$failFlag.nodata" -Value 'x'
    $r = Invoke-Report 'query204' ($common + @('-Engine', 'Query', '-SubscriptionId', $MockSubs[2].Id, '-SkipScopeSummary'))
    Remove-Item -LiteralPath "$failFlag.nodata"
    if ($r.Run) {
        $st = Get-Content -Raw (Join-Path $r.Run.FullName 'run.json') | ConvertFrom-Json
        Assert-True ($st.Status -eq 'Completed') "HTTP 204 month does not fail the run (status $($st.Status))"
        $jobs = Import-Csv (Join-Path $r.Run.FullName 'output\CollectionJobs.csv')
        Assert-True (@($jobs | Where-Object { $_.Note -like '*HTTP 204*' -and $_.State -eq 'Done' }).Count -eq 1) 'HTTP 204 recorded as a completed no-data month'
        $mt = Import-Csv (Join-Path $r.Run.FullName 'output\MonthlyTotals.csv')
        Assert-Close ([double]($mt | Where-Object Month -EQ $monthLabels[1]).Cost) (Get-MockExpectedTotal 1 @(2)) 'Single-subscription Query totals after a 204 month'
    }

    # 3. Cost Details at billing scope (one report per month for the whole estate)
    $r = Invoke-Report 'costdetails-billing' ($common + @('-CostDetailsScope', $MockBillingAccount))
    Test-RunOutputs $r 'Cost Details (billing scope)' -ExpectReconciliation
    $billingRun = $r.Run
    if ($billingRun) { Test-PivotsRenderInExcel (Get-ChildItem -LiteralPath $billingRun.FullName -Filter '*.xlsx' | Select-Object -First 1).FullName 'Cost Details (billing scope)' }

    # 3b. No Cost Management access at the summary scope: the access check detects it, the queries are skipped, one warning
    Set-Content -LiteralPath "$failFlag.mgdeny" -Value 'x'
    $before = Get-MockCallCount 'managementGroups/.*/query'
    $r = Invoke-Report 'mgdeny' ($common + @('-Engine', 'Query'))
    Remove-Item -LiteralPath "$failFlag.mgdeny"
    if ($r.Run) {
        $st = Get-Content -Raw (Join-Path $r.Run.FullName 'run.json') | ConvertFrom-Json
        Assert-True ($st.Status -eq 'Completed') "Denied summary scope does not affect run status (got $($st.Status))"
        $jobs = Import-Csv (Join-Path $r.Run.FullName 'output\CollectionJobs.csv')
        Assert-True (@($jobs | Where-Object Kind -EQ 'Scope').Count -eq 0) 'No scope-summary jobs scheduled after the access check found a denial'
        $errs = @(Import-Csv (Join-Path $r.Run.FullName 'output\Errors.csv'))
        Assert-True ($errs.Count -eq 1 -and $errs[0].Stage -eq 'Summary scope') "Exactly one summary-scope warning (got $($errs.Count))"
        $calls = (Get-MockCallCount 'managementGroups/.*/query') - $before
        Assert-True ($calls -eq 1) "Management group queried only once, by the access check (got $calls)"
        Assert-True ($r.Log -match 'Summary scope .*Warn') 'Access check reports the denied summary scope as a warning'
    }

    # 3c. Denial only on real queries (the access check passes): stop after the first denial, no retries, one warning per scope
    Set-Content -LiteralPath "$failFlag.mgdenygrouped" -Value 'x'
    $before = Get-MockCallCount 'managementGroups/.*/query.*"grouping"'
    $r = Invoke-Report 'mgdeny-run' ($common + @('-Engine', 'Query'))
    Remove-Item -LiteralPath "$failFlag.mgdenygrouped"
    if ($r.Run) {
        $st = Get-Content -Raw (Join-Path $r.Run.FullName 'run.json') | ConvertFrom-Json
        Assert-True ($st.Status -eq 'Completed') "Denied optional queries do not affect run status (got $($st.Status))"
        $jobs = Import-Csv (Join-Path $r.Run.FullName 'output\CollectionJobs.csv')
        $scopeJobs = @($jobs | Where-Object Kind -EQ 'Scope')
        Assert-True ($scopeJobs.Count -eq 9 -and @($scopeJobs | Where-Object State -NE 'Failed').Count -eq 0) "All 9 scope-summary jobs ended as Failed ($($scopeJobs.Count) jobs)"
        $calls = (Get-MockCallCount 'managementGroups/.*/query.*"grouping"') - $before
        Assert-True ($calls -ge 1 -and $calls -lt 9) "Stopped calling the denied scope early ($calls of 9 queries sent; no retries)"
        $errs = @(Import-Csv (Join-Path $r.Run.FullName 'output\Errors.csv'))
        Assert-True ($errs.Count -le 2) "Denials reported once per scope, not once per job ($($errs.Count) warning rows)"
        $mt = Import-Csv (Join-Path $r.Run.FullName 'output\MonthlyTotals.csv')
        Assert-Close ([double]($mt | Where-Object Month -EQ $monthLabels[0]).Cost) (Get-MockExpectedTotal 0) 'Cost data unaffected by the denied summary scope'
    }

    # 4. Partial failure then resume
    Set-Content -LiteralPath $failFlag -Value 'fail'
    $r = Invoke-Report 'resume' ($common + @('-Engine', 'Query', '-SkipScopeSummary'))
    Test-RunOutputs $r 'Query engine with simulated 403' -ExpectStatus 'Partial' -SubIndexes @(0, 2)
    Remove-Item -LiteralPath $failFlag
    if ($r.Run) {
        $log = & pwsh -NoProfile -File $script @common -ResumePath $r.Run.FullName *>&1 | Out-String
        Set-Content -LiteralPath (Join-Path $tmpRoot 'resume2.console.txt') -Value $log
        Test-RunOutputs ([pscustomobject]@{ Run = $r.Run; Log = $log }) 'Resumed run'
    }

    # 5. Offline rebuild (mock stopped) with different analysis settings
    try { $null = Invoke-RestMethod "$arm/shutdown" -TimeoutSec 5 } catch { }
    Start-Sleep -Seconds 1
    if ($billingRun) {
        $log = & pwsh -NoProfile -File $script -RebuildFromPath $billingRun.FullName -TopN 5 -RankingMethod Avg3 *>&1 | Out-String
        Set-Content -LiteralPath (Join-Path $tmpRoot 'rebuild.console.txt') -Value $log
        $inc = Import-Csv (Join-Path $billingRun.FullName 'output\Increase_Resource.csv')
        Assert-True ($inc.Count -eq 5) 'Rebuild re-ran analysis offline with new parameters (TopN 5)'
        $state = Get-Content -Raw (Join-Path $billingRun.FullName 'run.json') | ConvertFrom-Json
        Assert-True ($state.Status -eq 'Completed') 'Rebuild completed without Azure access'
    }
}
finally {
    $env:PATH = $oldPath
    if (-not $mock.HasExited) { Stop-Process -Id $mock.Id -Force -ErrorAction SilentlyContinue }
    Write-Host "`nResults: $script:Pass passed, $script:Fail failed" -ForegroundColor $(if ($script:Fail) { 'Red' } else { 'Green' })
    if ($KeepOutput -or $script:Fail) { Write-Host "Test output kept in $tmpRoot" } else { Remove-Item -Recurse -Force $tmpRoot -ErrorAction SilentlyContinue }
}
exit [int]($script:Fail -gt 0)
#endregion
