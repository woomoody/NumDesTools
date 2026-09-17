<#
.SYNOPSIS
    Hermes state.db 安全备份（SQLite online backup API，不锁库、不撕裂）。
    由 Backup-Sessions.ps1 在每轮会话备份后调用（dot-source 后作为函数使用）。
    产出: <RepoPath>\hermes\state.db  (干净的单文件快照，git 自动去重)
#>
function Backup-HermesState {
    param(
        [Parameter(Mandatory = $true)] [string] $RepoPath,
        [string] $StateDbPath = "$env:LOCALAPPDATA\hermes\state.db",
        [string] $StagingSubdir = 'hermes'
    )

    $result = [pscustomobject]@{
        Backed  = $false
        Bytes   = 0
        Message = ''
    }

    if (-not (Test-Path -LiteralPath $StateDbPath)) {
        $result.Message = "state.db not found: $StateDbPath"
        return $result
    }

    $stagingDir = Join-Path $RepoPath $StagingSubdir
    if (-not (Test-Path -LiteralPath $stagingDir)) {
        New-Item -ItemType Directory -Path $stagingDir -Force | Out-Null
    }
    $snapshot = Join-Path $stagingDir 'state.db'
    $tmp = "$snapshot.tmp"

    # SQLite online backup: 对源库只加共享锁一瞬间，产出一致性完整的单文件副本
    $commands = ".open `"$StateDbPath`"`n.backup `"$tmp`""
    $out = $commands | & sqlite3 2>&1
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $tmp)) {
        # 回退: python sqlite3（Windows 上 python 一定有）
        $py = @"
import sqlite3
src = sqlite3.connect(r'$StateDbPath')
dst = sqlite3.connect(r'$tmp')
src.backup(dst)
dst.close(); src.close()
"@
        $py | & python 2>&1 | Out-Null
        if (-not (Test-Path -LiteralPath $tmp)) {
            $result.Message = "sqlite backup failed: $out"
            return $result
        }
    }

    # 校验快照是合法 SQLite 文件且非空
    $head = Get-Content -LiteralPath $tmp -TotalCount 1 -ErrorAction SilentlyContinue
    if (-not $head -or -not $head.StartsWith('SQLite format 3')) {
        $result.Message = 'snapshot invalid (not a sqlite file)'
        Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue
        return $result
    }

    # 原子替换旧快照
    Move-Item -LiteralPath $tmp -Destination $snapshot -Force

    $result.Backed = $true
    $result.Bytes = (Get-Item -LiteralPath $snapshot).Length
    $result.Message = "state.db snapshot ok ($([math]::Round($result.Bytes / 1MB, 1)) MB)"
    return $result
}
