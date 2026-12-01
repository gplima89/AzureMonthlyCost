# Offline mock of the Azure endpoints used by Get-AzureCostReport.ps1 (test use only).
# Serves: Resource Graph, Cost Management Query, Cost Details reports + blob downloads, billing accounts.
param(
    [Parameter(Mandatory)][int]$Port,
    [Parameter(Mandatory)][string]$WindowStart,
    [string]$FailFlag,
    [string]$LogPath
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Web
. (Join-Path $PSScriptRoot 'MockData.ps1')

$base = "http://localhost:$Port"
$listener = [System.Net.HttpListener]::new()
$listener.Prefixes.Add("$base/")
$listener.Start()
$ops = @{}
$script:queryCalls = 0
$script:costDetailsThrottled = $false
$resources = @{}
for ($s = 0; $s -lt $MockSubs.Count; $s++) { $resources[$s] = @(for ($i = 0; $i -lt $MockSubs[$s].Count; $i++) { Get-MockResource $s $i }) }

function Send-Json($ctx, [int]$status, $obj, [hashtable]$headers) {
    $body = if ($obj -is [string]) { $obj } elseif ($null -eq $obj) { '' } else { $obj | ConvertTo-Json -Depth 20 -Compress }
    Send-Text $ctx $status $body 'application/json' $headers
}
function Send-Text($ctx, [int]$status, [string]$body, [string]$type, [hashtable]$headers) {
    $resp = $ctx.Response
    $resp.StatusCode = $status
    if ($headers) { foreach ($k in $headers.Keys) { $resp.AddHeader($k, [string]$headers[$k]) } }
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($body)
    $resp.ContentType = $type
    $resp.ContentLength64 = $bytes.Length
    if ($bytes.Length) { $resp.OutputStream.Write($bytes, 0, $bytes.Length) }
    $resp.Close()
}
function SubIndex([string]$id) { for ($s = 0; $s -lt $MockSubs.Count; $s++) { if ($MockSubs[$s].Id -eq $id) { return $s } }; return -1 }
function CsvQ([string]$v) { if ($v -match '[",\r\n]') { '"' + $v.Replace('"', '""') + '"' } else { $v } }

function Get-CostDetailsCsv([int[]]$subIdx, [string]$month) {
    $k = Get-MockMonthIndex $WindowStart $month
    $y = [int]$month.Substring(0, 4); $m = [int]$month.Substring(5, 2)
    $d1 = '{0:00}/01/{1}' -f $m, $y; $d2 = '{0:00}/15/{1}' -f $m, $y
    $rows = [System.Collections.Generic.List[string]]::new()
    foreach ($s in $subIdx) {
        $sub = $MockSubs[$s]
        foreach ($r in $resources[$s]) {
            $i = [int]($r.Name -replace '\D', '')
            $c = Get-MockCost $s $i $k
            if ($c -eq 0) { continue }
            $h1 = [math]::Round($c / 2, 2); $h2 = [math]::Round($c - $h1, 2)
            $tags = '"Environment": "' + $r.Tags.Environment + '","Owner": "' + $r.Tags.Owner.Replace('"', '\"') + '"'
            foreach ($pair in @(@($d1, $h1), @($d2, $h2))) {
                $rows.Add((@($sub.Id, $sub.Name, $pair[0], $r.Id, $r.Rg, ($r.Location.ToUpper()), $r.Meter, ([string]$pair[1]), 'USD', 'OnDemand', 'Usage', 'Azure', $tags) | ForEach-Object { CsvQ $_ }) -join ',')
            }
        }
        $rows.Add((@($sub.Id, $sub.Name, $d1, '', '', '', 'Marketplace Services', [string]$MockNonResourceCost, 'USD', 'OnDemand', 'Purchase', 'Marketplace', '') | ForEach-Object { CsvQ $_ }) -join ',')
    }
    return $rows
}
$cdHeader = 'SubscriptionId,SubscriptionName,Date,ResourceId,ResourceGroup,ResourceLocation,MeterCategory,CostInBillingCurrency,BillingCurrencyCode,PricingModel,ChargeType,PublisherType,Tags'

function Get-QueryRows([int]$s, [string]$month, [string[]]$groupBy) {
    $k = Get-MockMonthIndex $WindowStart $month
    $bm = "$month-01T00:00:00"
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($r in $resources[$s]) {
        $i = [int]($r.Name -replace '\D', '')
        $c = Get-MockCost $s $i $k
        if ($c -eq 0) { continue }
        $rows.Add(@($c, $bm, $r.Id, $r.Meter, 'USD'))
    }
    $rows.Add(@($MockNonResourceCost, $bm, '', 'Marketplace Services', 'USD'))
    return $rows
}

while ($listener.IsListening) {
    $ctx = $listener.GetContext()
    $req = $ctx.Request
    $path = $req.Url.AbsolutePath
    $query = [System.Web.HttpUtility]::ParseQueryString($req.Url.Query)
    $body = if ($req.HasEntityBody) { [System.IO.StreamReader]::new($req.InputStream).ReadToEnd() } else { '' }
    if ($LogPath) { Add-Content -LiteralPath $LogPath -Value ("{0} {1} {2}" -f $req.HttpMethod, $req.Url.PathAndQuery, $(if ($body.Length -gt 1000) { $body.Substring(0, 1000) } else { $body })) }
    try {
        if ($path -eq '/shutdown') { Send-Text $ctx 200 'bye' 'text/plain' $null; break }

        if ($path -eq '/providers/Microsoft.ResourceGraph/resources') {
            $b = $body | ConvertFrom-Json
            $q = [string]$b.query
            $subsReq = @($b.PSObject.Properties['subscriptions'] | ForEach-Object { $_.Value })
            $idx = if ($subsReq.Count) { @($subsReq | ForEach-Object { SubIndex $_ } | Where-Object { $_ -ge 0 }) } else { @(0..($MockSubs.Count - 1)) }
            if ($q -match 'resourcecontainers') {
                $data = foreach ($s in 0..($MockSubs.Count - 1)) {
                    [ordered]@{ subscriptionId = $MockSubs[$s].Id; name = $MockSubs[$s].Name; state = 'Enabled'; quotaId = 'EnterpriseAgreement_2014-09-01'
                        mgChain = @(@{ name = 'mg-apps'; displayName = 'Applications' }, @{ name = $MockTenant; displayName = 'Tenant Root Group' }) }
                }
                Send-Json $ctx 200 @{ totalRecords = $MockSubs.Count; count = $MockSubs.Count; resultTruncated = 'false'; data = @($data) } $null; continue
            }
            if ($q -match 'advisorresources') {
                $r0 = $resources[0][0]
                $data = @(
                    [ordered]@{ id = '/adv/1'; subscriptionId = $MockSubs[0].Id; resourceId = $r0.Id; impactedField = 'microsoft.compute/virtualmachines'; impactedValue = 'vm-0'; impact = 'High'; problem = 'Right-size or shutdown underutilized virtual machines'; solution = 'Resize'; annualSavings = 1200.5; savingsAmount = 100.04; savingsCurrency = 'USD'; term = ''; lookbackPeriod = '7'; lastUpdated = '2026-11-01' },
                    [ordered]@{ id = '/adv/2'; subscriptionId = $MockSubs[1].Id; resourceId = "/subscriptions/$($MockSubs[1].Id)"; impactedField = 'microsoft.subscriptions/subscriptions'; impactedValue = $MockSubs[1].Id; impact = 'Medium'; problem = 'Buy reserved instances'; solution = 'Purchase RI'; annualSavings = $null; savingsAmount = 50; savingsCurrency = 'USD'; term = 'P1Y'; lookbackPeriod = '30'; lastUpdated = '2026-11-01' }
                ) | Where-Object { (SubIndex $_.subscriptionId) -in $idx }
                Send-Json $ctx 200 @{ totalRecords = @($data).Count; count = @($data).Count; resultTruncated = 'false'; data = @($data) } $null; continue
            }
            $existing = @(foreach ($s in $idx) { $resources[$s] | Where-Object Exists }) | Sort-Object Id
            if ($q -match '\|\s*count') {
                Send-Json $ctx 200 @{ totalRecords = 1; count = 1; resultTruncated = 'false'; data = @(@{ Count = $existing.Count }) } $null; continue
            }
            $skip = 0
            $opt = $b.options
            if ($opt.PSObject.Properties['$skipToken']) { $skip = [int]$opt.'$skipToken' }
            $page = @($existing | Select-Object -Skip $skip -First 1000)
            $data = foreach ($r in $page) {
                [ordered]@{ id = $r.Id; name = $r.Name; type = $r.Type; location = $r.Location; resourceGroup = $r.Rg; subscriptionId = $r.Sub; kind = ''
                    skuName = $(if ($r.Type -like '*storage*') { 'Standard_LRS' } else { '' }); skuTier = ''; skuCapacity = ''
                    vmSize = $(if ($r.Type -like '*virtualmachines') { 'Standard_D4s_v5' } else { '' }); propSku = ''; powerState = ''; tags = $r.Tags; orphanReason = $r.Orphan }
            }
            $resp = [ordered]@{ totalRecords = $existing.Count; count = $page.Count; resultTruncated = 'false'; data = @($data) }
            if ($skip + $page.Count -lt $existing.Count) { $resp['$skipToken'] = [string]($skip + $page.Count) }
            Send-Json $ctx 200 $resp $null; continue
        }

        if ($path -eq '/providers/Microsoft.Billing/billingAccounts') {
            Send-Json $ctx 200 @{ value = @(@{ name = '123456'; properties = @{ agreementType = 'EnterpriseAgreement'; displayName = 'Contoso EA' } }) } $null; continue
        }

        if ($path -match '/providers/Microsoft.CostManagement/query$') {
            $script:queryCalls++
            if ($path -like '/providers/Microsoft.Management/*' -and $FailFlag -and ((Test-Path -LiteralPath "$FailFlag.mgdeny") -or ((Test-Path -LiteralPath "$FailFlag.mgdenygrouped") -and $body -match '"grouping"'))) {
                Send-Json $ctx 401 @{ error = @{ code = 'RBACAccessDenied'; message = 'The client does not have authorization to perform action. Request ID: NoHttpContext' } } $null; continue
            }
            if ($query['$top']) { Send-Json $ctx 400 @{ error = @{ code = 'BadRequest'; message = 'Invalid query parameter $top' } } $null; continue }
            if (-not $script:throttled -and $path -match '^/subscriptions/' -and $body -match 'grouping') { $script:throttled = $true; Send-Json $ctx 429 @{ error = @{ code = '429'; message = 'Too many requests' } } @{ 'x-ms-ratelimit-microsoft.costmanagement-qpu-retry-after' = '1' }; continue }
            $b = $body | ConvertFrom-Json
            $month = [regex]::Match($body, '"from"\s*:\s*"(\d{4}-\d{2})').Groups[1].Value
            $groups = @($b.dataset.PSObject.Properties['grouping'] | ForEach-Object { $_.Value } | ForEach-Object { $_.name })
            $skip = if ($query['$skiptoken']) { [int]$query['$skiptoken'] } else { 0 }
            if ($path -match '^/subscriptions/([^/]+)/') {
                $s = SubIndex $Matches[1]
                if ($FailFlag -and (Test-Path -LiteralPath $FailFlag) -and $s -eq 1) { Send-Json $ctx 403 @{ error = @{ code = 'AuthorizationFailed'; message = 'Simulated permission failure' } } $null; continue }
                if ($s -eq 2 -and (Get-MockMonthIndex $WindowStart $month) -eq 0 -and $FailFlag -and (Test-Path -LiteralPath "$FailFlag.nodata")) { Send-Text $ctx 204 '' 'application/json' $null; continue }
                if ($groups.Count -eq 0) {
                    Send-Json $ctx 200 @{ properties = @{ columns = @(@{ name = 'Cost'; type = 'Number' }, @{ name = 'Currency'; type = 'String' }); rows = @(, @(1.0, 'USD')) } } $null; continue
                }
                $all = Get-QueryRows $s $month $groups
                $page = @($all | Select-Object -Skip $skip -First 1000)
                $props = [ordered]@{ columns = @(@{ name = 'Cost'; type = 'Number' }, @{ name = 'BillingMonth'; type = 'Datetime' }, @{ name = 'ResourceId'; type = 'String' }, @{ name = 'MeterCategory'; type = 'String' }, @{ name = 'Currency'; type = 'String' }); rows = @($page | ForEach-Object { , $_ }) }
                if ($skip + $page.Count -lt $all.Count) { $props.nextLink = "$base$($req.Url.AbsolutePath)?api-version=2023-11-01&`$skiptoken=$($skip + $page.Count)" }
                Send-Json $ctx 200 @{ properties = $props } $null; continue
            }
            # scope summary (management group / billing): SubscriptionId + dimension
            $dim = @($groups | Where-Object { $_ -ne 'SubscriptionId' })[0]
            $k = Get-MockMonthIndex $WindowStart $month
            $rows = foreach ($s in 0..($MockSubs.Count - 1)) {
                $usage = 0.0; for ($i = 0; $i -lt $MockSubs[$s].Count; $i++) { $usage += Get-MockCost $s $i $k }
                $usage = [math]::Round($usage, 2)
                switch ($dim) {
                    'ChargeType' { , @($usage, "$month-01T00:00:00", $MockSubs[$s].Id, 'Usage', 'USD'); , @($MockNonResourceCost, "$month-01T00:00:00", $MockSubs[$s].Id, 'Purchase', 'USD') }
                    'PublisherType' { , @($usage, "$month-01T00:00:00", $MockSubs[$s].Id, 'Azure', 'USD'); , @($MockNonResourceCost, "$month-01T00:00:00", $MockSubs[$s].Id, 'Marketplace', 'USD') }
                    default { , @(($usage + $MockNonResourceCost), "$month-01T00:00:00", $MockSubs[$s].Id, 'OnDemand', 'USD') }
                }
            }
            Send-Json $ctx 200 @{ properties = @{ columns = @(@{ name = 'Cost'; type = 'Number' }, @{ name = 'BillingMonth'; type = 'Datetime' }, @{ name = 'SubscriptionId'; type = 'String' }, @{ name = $dim; type = 'String' }, @{ name = 'Currency'; type = 'String' }); rows = @($rows) } } $null; continue
        }

        if ($path -match '^(.*)/providers/Microsoft.CostManagement/generateCostDetailsReport$') {
            $scope = $Matches[1]
            if (-not $script:costDetailsThrottled) {
                $script:costDetailsThrottled = $true
                Send-Json $ctx 429 @{ error = @{ code = '429'; message = 'Too many requests. Please retry after 6 second(s)' } } @{ 'Retry-After' = '6' }
                continue
            }
            $month = [regex]::Match($body, '"start"\s*:\s*"(\d{4}-\d{2})').Groups[1].Value
            if ($scope -match '^/subscriptions/([^/]+)$') {
                $s = SubIndex $Matches[1]
                if ($s -eq 2) { Send-Json $ctx 400 @{ error = @{ code = 'BadRequest'; message = 'Cost details are not supported for this subscription offer.' } } $null; continue }
                $subsForOp = @($s)
            }
            elseif ($scope -eq $MockBillingAccount) { $subsForOp = @(0, 1, 2) }
            else { Send-Json $ctx 404 @{ error = @{ code = 'NotFound'; message = "Unknown scope $scope" } } $null; continue }
            $id = [guid]::NewGuid().ToString()
            $ops[$id] = @{ Subs = $subsForOp; Month = $month; Polls = 0; Scope = $scope }
            Send-Json $ctx 202 '' @{ Location = "$base$scope/providers/Microsoft.CostManagement/costDetailsOperationResults/$($id)?api-version=2025-03-01"; 'Retry-After' = '1' }; continue
        }

        if ($path -match '/providers/Microsoft.CostManagement/costDetailsOperationResults/([^/]+)$') {
            $op = $ops[$Matches[1]]
            if (-not $op) { Send-Json $ctx 404 @{ error = @{ code = 'NotFound' } } $null; continue }
            $op.Polls++
            if ($op.Polls -lt 2) { Send-Json $ctx 202 '' @{ 'Retry-After' = '1' }; continue }
            $id = $Matches[1]
            if (-not $op.Parts) {
                $rows = @(Get-CostDetailsCsv $op.Subs $op.Month)
                $half = [math]::Floor($rows.Count / 2)
                $op.Parts = @(
                    [System.Text.Encoding]::UTF8.GetBytes((@($cdHeader) + $rows[0..($half - 1)]) -join "`r`n"),
                    [System.Text.Encoding]::UTF8.GetBytes((@($cdHeader) + $rows[$half..($rows.Count - 1)]) -join "`r`n"))
            }
            Send-Json $ctx 200 @{ id = "$($op.Scope)/providers/Microsoft.CostManagement/costDetailsOperationResults/$id"; status = 'Completed'; validTill = [datetime]::UtcNow.AddHours(1).ToString('o')
                manifest = @{ manifestVersion = '2025-03-01'; dataFormat = 'Csv'; blobCount = 2; compressData = $false; blobs = @(@{ blobLink = "$base/blob/$id/0?sig=abc"; byteCount = $op.Parts[0].Length }, @{ blobLink = "$base/blob/$id/1?sig=abc"; byteCount = $op.Parts[1].Length }) } } $null; continue
        }

        if ($path -match '^/blob/([^/]+)/(\d)$') {
            if ($req.Headers['Authorization']) { Send-Text $ctx 400 'Authorization header must not be sent to blob storage' 'text/plain' $null; continue }
            $op = $ops[$Matches[1]]; $part = [int]$Matches[2]
            $bytes = $op.Parts[$part]
            $resp = $ctx.Response; $resp.StatusCode = 200; $resp.ContentType = 'text/csv'; $resp.ContentLength64 = $bytes.Length
            $resp.OutputStream.Write($bytes, 0, $bytes.Length); $resp.Close(); continue
        }

        Send-Json $ctx 404 @{ error = @{ code = 'NotFound'; message = "No mock for $($req.HttpMethod) $path" } } $null
    }
    catch {
        try { Send-Json $ctx 500 @{ error = @{ code = 'MockError'; message = $_.Exception.Message } } $null } catch { }
        if ($LogPath) { Add-Content -LiteralPath $LogPath -Value "MOCK ERROR: $($_.Exception.Message) $($_.ScriptStackTrace)" }
    }
}
$listener.Stop()
