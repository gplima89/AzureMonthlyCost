# Deterministic synthetic estate shared by the mock ARM server and the test assertions.
$script:MockTenant = '11111111-1111-1111-1111-111111111111'
$script:MockSubs = @(
    @{ Id = 'aaaaaaaa-0000-0000-0000-000000000001'; Name = 'Sub-Prod'; Count = 1500; Env = 'Prod' },
    @{ Id = 'aaaaaaaa-0000-0000-0000-000000000002'; Name = 'Sub-Dev'; Count = 600; Env = 'Dev' },
    @{ Id = 'aaaaaaaa-0000-0000-0000-000000000003'; Name = 'Sub-Legacy'; Count = 400; Env = 'Test' }
)
$script:MockBillingAccount = '/providers/Microsoft.Billing/billingAccounts/123456'

function Get-MockResource {
    param([int]$SubIndex, [int]$I)
    $sub = $script:MockSubs[$SubIndex]
    $rg = "rg-$($I % 7)"
    switch ($I % 3) {
        0 { $type = 'microsoft.compute/virtualmachines'; $id = "/subscriptions/$($sub.Id)/resourcegroups/$rg/providers/microsoft.compute/virtualmachines/vm-$I"; $meter = 'Virtual Machines' }
        1 { $type = 'microsoft.storage/storageaccounts'; $id = "/subscriptions/$($sub.Id)/resourcegroups/$rg/providers/microsoft.storage/storageaccounts/st$I"; $meter = 'Storage' }
        default { $type = 'microsoft.sql/servers/databases'; $id = "/subscriptions/$($sub.Id)/resourcegroups/$rg/providers/microsoft.sql/servers/sql$SubIndex/databases/db$I"; $meter = 'SQL Database' }
    }
    $owner = if ($SubIndex -eq 0 -and $I -eq 3) { '=HYPERLINK("http://evil","x")' } else { "team$($I % 4)" }
    [pscustomobject]@{
        Id = $id; Name = ($id -split '/')[-1]; Type = $type; Rg = $rg; Sub = $sub.Id; SubName = $sub.Name; Meter = $meter
        Location = $(if ($I % 2) { 'eastus' } else { 'westeurope' })
        Tags = [ordered]@{ Environment = $sub.Env; Owner = $owner }
        Exists = ($I % 89 -ne 0)
        Orphan = $(if ($I % 41 -eq 0) { 'Unattached managed disk' } else { '' })
    }
}

# K = month index relative to the window start (0-based)
function Get-MockCost {
    param([int]$SubIndex, [int]$I, [int]$K)
    if ($I % 97 -eq 0 -and $K -eq 0) { return 0.0 }
    if ($I % 89 -eq 0 -and $K -ge 2) { return 0.0 }
    $base = 10 + ($I % 50) + $SubIndex * 3
    $trend = (($I % 5) - 2) * 1.5 * $K
    $c = [math]::Round([math]::Max(0.0, $base + $trend), 2)
    if ($SubIndex -eq 0 -and $I -eq 5 -and $K -eq 2) { $c += 500 }
    return $c
}

$script:MockNonResourceCost = 5.0

function Get-MockMonthIndex {
    param([string]$WindowStart, [string]$Date)
    $ws = [int]$WindowStart.Substring(0, 4) * 12 + [int]$WindowStart.Substring(5, 2)
    $d = [int]$Date.Substring(0, 4) * 12 + [int]$Date.Substring(5, 2)
    return $d - $ws
}

function Get-MockExpectedTotal {
    param([int]$K, [int[]]$SubIndexes = @(0, 1, 2))
    $t = 0.0
    foreach ($s in $SubIndexes) {
        for ($i = 0; $i -lt $script:MockSubs[$s].Count; $i++) { $t += Get-MockCost $s $i $K }
        $t += $script:MockNonResourceCost
    }
    return [math]::Round($t, 2)
}
