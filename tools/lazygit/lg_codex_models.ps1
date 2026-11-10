# Codex model discovery helpers. No fixed model IDs and no credential reads.
function Get-CodexLunaPreference {
    param([string]$StatePath, [string]$CodexHome)
    try {
        $state = Get-Content -LiteralPath $StatePath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
        if ($state.codexHome -eq $CodexHome) { return [string]$state.lastSuccessfulModel }
    } catch { }
    return ''
}

function Set-CodexLunaPreference {
    param([string]$StatePath, [string]$CodexHome, [string]$Model, [string[]]$Models)
    $parent = Split-Path -Parent $StatePath
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
    $temporary = Join-Path $parent ([guid]::NewGuid().ToString('N') + '.tmp')
    try {
        $state = @{ codexHome = $CodexHome; lastSuccessfulModel = $Model; availableModels = $Models; updatedAt = [datetime]::UtcNow.ToString('o') }
        [IO.File]::WriteAllText($temporary, ($state | ConvertTo-Json -Depth 4), [Text.UTF8Encoding]::new($false))
        Move-Item -LiteralPath $temporary -Destination $StatePath -Force
    } finally {
        if (Test-Path -LiteralPath $temporary) { Remove-Item -LiteralPath $temporary -Force }
    }
}

function Get-CodexFailureKind {
    param([string]$Output)
    if ($Output -match '(?i)\b401\b|unauthori[sz]ed|not logged in|authentication|refresh_token|token.{0,40}expired') { return 'auth' }
    if ($Output -match '(?i)model_not_(found|available)|(?:model[^\r\n]{0,120}(?:not supported|not found|does not exist|not available|unavailable|not have access))|(?:not have access to[^\r\n]{0,40}model)') { return 'model' }
    return 'other'
}

function Invoke-CodexCommitAttempt {
    param([string]$CodexPath, [string[]]$CodexArgs, [string]$Prompt)
    try {
        $output = @($Prompt | & $CodexPath @CodexArgs 2>&1)
        return @{ exitCode = $LASTEXITCODE; output = ($output -join "`n") }
    } catch {
        return @{ exitCode = 1; output = $_.Exception.Message }
    }
}

function Select-CodexLunaModels {
    param([object[]]$Models, [string]$PreferredModel = '')
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::Ordinal)
    $ranked = @(foreach ($item in $Models) {
        $id = [string]$item.model
        if ($item.hidden -eq $true -or $id -cnotmatch '^gpt-(\d+(?:\.\d+){0,3})-luna(?:-[a-z0-9][a-z0-9.-]*)?$') { continue }
        $versionParts = @($Matches[1] -split '\.')
        while ($versionParts.Count -lt 4) { $versionParts += '0' }
        $version = $null
        if (-not [version]::TryParse(($versionParts -join '.'), [ref]$version)) { continue }
        if ($seen.Add($id)) { [pscustomobject]@{ Id = $id; Version = $version } }
    })
    $sorted = @($ranked | Sort-Object -Property @{ Expression = 'Version'; Descending = $true }, Id | ForEach-Object { $_.Id })
    if ($PreferredModel -and $sorted -ccontains $PreferredModel) { $PreferredModel }
    $sorted | Where-Object { $_ -cne $PreferredModel }
}

function Get-CodexModelCatalog {
    param(
        [string]$CodexPath,
        [string]$WorkingDirectory,
        [int]$TimeoutMilliseconds = 20000
    )
    # A private stdio server only lists models; never attaches to/restarts the user's daemon.
    $start = [Diagnostics.ProcessStartInfo]::new()
    $start.FileName = $CodexPath
    if ([IO.Path]::GetExtension($CodexPath) -eq '.ps1') {
        $start.FileName = (Get-Process -Id $PID).Path
        foreach ($arg in @('-NoProfile', '-File', $CodexPath)) { $start.ArgumentList.Add($arg) }
    }
    foreach ($arg in @('app-server', '--listen', 'stdio://', '-c', 'model_provider="openai"')) { $start.ArgumentList.Add($arg) }
    $start.WorkingDirectory = $WorkingDirectory
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $start.RedirectStandardInput = $true
    $start.RedirectStandardOutput = $true
    $start.RedirectStandardError = $true
    $start.StandardInputEncoding = [Text.UTF8Encoding]::new($false)
    $start.StandardOutputEncoding = [Text.UTF8Encoding]::new($false)
    $process = [Diagnostics.Process]::new()
    $process.StartInfo = $start
    $started = $false
    $clock = [Diagnostics.Stopwatch]::StartNew()
    try {
        $started = $process.Start()
        $stderr = $process.StandardError.ReadToEndAsync()
        $rpc = {
            param($id, $method, $parameters)
            $request = @{ id = $id; method = $method; params = $parameters } | ConvertTo-Json -Depth 8 -Compress
            $process.StandardInput.WriteLine($request)
            $process.StandardInput.Flush()
            while ($true) {
                $remaining = $TimeoutMilliseconds - [int]$clock.ElapsedMilliseconds
                if ($remaining -le 0) { throw 'Codex model/list timed out' }
                $read = $process.StandardOutput.ReadLineAsync()
                if (-not $read.Wait($remaining)) { throw 'Codex model/list timed out' }
                if ($null -eq $read.Result) { throw 'Codex catalog server closed its output' }
                $message = $read.Result | ConvertFrom-Json
                if ($message.PSObject.Properties.Name -notcontains 'id' -or $message.id -ne $id) { continue }
                if ($message.error) { throw "Codex catalog RPC failed (code $($message.error.code))" }
                return $message.result
            }
        }
        $null = & $rpc 0 'initialize' @{ clientInfo = @{ name = 'lazygit_luna_models'; version = '1.0' } }
        $process.StandardInput.WriteLine('{"method":"initialized","params":{}}')
        $process.StandardInput.Flush()
        $models = [Collections.Generic.List[object]]::new()
        $cursors = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $cursor = $null
        for ($page = 1; $page -le 100; $page++) {
            $result = & $rpc $page 'model/list' @{ limit = 100; cursor = $cursor; includeHidden = $false }
            if ($null -eq $result -or $result.PSObject.Properties.Name -notcontains 'data' -or $result.data -isnot [array]) {
                throw 'Codex model/list returned an invalid catalog'
            }
            foreach ($model in $result.data) { $models.Add($model) }
            $cursor = $result.nextCursor
            if (-not $cursor) { return $models.ToArray() }
            if (-not $cursors.Add($cursor)) { throw 'Codex model/list repeated a pagination cursor' }
        }
        throw 'Codex model/list exceeded the pagination limit'
    } finally {
        if ($started) {
            $process.StandardInput.Close()
            if (-not $process.WaitForExit(1000)) {
                $process.Kill($true)
                $process.WaitForExit()
            }
        }
        $process.Dispose()
    }
}
