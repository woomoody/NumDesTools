# Offline JSON-RPC transport fixture; these are synthetic model IDs, not live results.
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
if ($env:LG_CODEX_CATALOG_TEST_PID) { [IO.File]::WriteAllText($env:LG_CODEX_CATALOG_TEST_PID, [string]$PID) }
while ($null -ne ($line = [Console]::ReadLine())) {
    $request = $line | ConvertFrom-Json
    if ($request.method -eq 'initialize') {
        @{ id = $request.id; result = @{} } | ConvertTo-Json -Compress
    } elseif ($request.method -eq 'model/list') {
        switch ($env:LG_CODEX_CATALOG_TEST_MODE) {
            'timeout' { Start-Sleep -Seconds 10; continue }
            'invalid' { @{ id = $request.id; result = @{ unexpected = @() } } | ConvertTo-Json -Compress; continue }
            'cycle' { @{ id = $request.id; result = @{ data = @(); nextCursor = 'same' } } | ConvertTo-Json -Compress; continue }
        }
        if (-not $request.params.cursor) {
            $result = @{ data = @(@{ model = 'gpt-8-luna'; hidden = $false }); nextCursor = 'page-two' }
        } else {
            $result = @{ data = @(@{ model = 'gpt-9-luna'; hidden = $false }); nextCursor = $null }
        }
        @{ id = $request.id; result = $result } | ConvertTo-Json -Depth 6 -Compress
    }
}
