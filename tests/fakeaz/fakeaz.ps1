# Fake Azure CLI used by the offline tests. Returns a dummy token; never contacts Azure.
$joined = $args -join ' '
if ($joined -like 'account show*') {
    '{"tenantId":"11111111-1111-1111-1111-111111111111","user":{"name":"test@contoso.com"},"id":"aaaaaaaa-0000-0000-0000-000000000001"}'
    exit 0
}
if ($joined -like 'account get-access-token*') {
    $exp = [DateTimeOffset]::UtcNow.AddHours(1).ToUnixTimeSeconds()
    '{"accessToken":"fake-token-for-tests","expires_on":' + $exp + ',"expiresOn":"2099-01-01 00:00:00.000000","tokenType":"Bearer"}'
    exit 0
}
[Console]::Error.WriteLine("fake az: unsupported command '$joined'")
exit 2
