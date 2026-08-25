#!/usr/bin/env pwsh
# AI 生成 commit message 并提交
# 1. 读取 staged diff（无 staged 则读 unstaged）
# 2. 调 LiteLLM 生成结构化提交信息
# 3. 校验格式后直接 git commit

$ErrorActionPreference = "Stop"

# UTF-8 编码
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$LITELLM_URL = "https://litellm.solotopia.net/v1/chat/completions"
$LITELLM_KEY = $env:LITELLM_API_KEY
if (-not $LITELLM_KEY) {
    Write-Error "未找到 LITELLM_API_KEY，请先配置本机用户环境变量。"
    exit 1
}
$MODEL = "deepseek-v4-flash"

# 1. 获取 diff
function Get-ChangedFiles($staged) {
    if ($staged) {
        return @(git diff --cached --name-only)
    }

    return @(git diff --name-only)
}

function Get-FilteredDiff($staged) {
    $files = Get-ChangedFiles $staged
    $hashNamedXlsxFiles = @($files | Where-Object {
        [System.IO.Path]::GetFileName($_) -like '*#*.xlsx'
    })

    # 设计表单独提交时保留其 diff；混合配置表提交时只让 AI 分析其他文件。
    $includeHashNamedXlsx = $files.Count -eq 1 -and $hashNamedXlsxFiles.Count -eq 1
    $files = $files | Where-Object {
        $_ -notmatch "\.xlsm$" -and
        $_ -notmatch "^~" -and
        ($includeHashNamedXlsx -or $_ -notin $hashNamedXlsxFiles)
    }
    if (-not $files) { return "" }
    $parts = foreach ($f in $files) {
        if ($staged) { git diff --cached -- $f } else { git diff -- $f }
    }
    return ($parts -join "`n")
}

$diff = Get-FilteredDiff $true
if (-not $diff) {
    $diff = Get-FilteredDiff $false
    if ($diff) {
        git add -A
        Write-Output "Staged all unstaged changes."
    }
}
if (-not $diff) {
    Write-Output "No changes to commit."
    exit 0
}

# 截断超长 diff（deepseek-v4-flash 上下文有限）
if ($diff.Length -gt 30000) {
    $diff = $diff.Substring(0, 30000) + "`n... (truncated)"
}

# 2. 调 LiteLLM 生成 commit message
$prompt = @"
根据以下 git diff 生成一条中文 Git commit message，输出标题和可选正文。

规则：
- 第一行必须严格使用：`【AI生成】类型【活动名/功能名集合（活动ID或功能描述）】更改内容描述`
- 类型只能用 feat、fix、refactor、chore、docs、style、perf、test
- 第二个方括号必须指出受影响的活动/功能；有活动 ID 就写 ID，没有就写简洁功能描述
- 第一行必须是一行完整标题，不超过 120 个字符
- 第一行之后可以有 1～3 行正文，说明改了什么、为什么改或如何验证
- 不要输出 Markdown 代码块、引号、标题说明或其他解释
- 如果改动涉及多个活动/功能，把它们合并到同一个范围块中

git diff:
$diff
"@

$body = @{
    model = $MODEL
    messages = @(@{ role = "user"; content = $prompt })
    max_tokens = 2000  # deepseek-v4-flash 是 reasoning 模型，reasoning_tokens 占配额，200 太少会 content 空
} | ConvertTo-Json -Depth 5

try {
    $resp = Invoke-RestMethod -Uri $LITELLM_URL -Method POST `
        -Headers @{ "Authorization" = "Bearer $LITELLM_KEY"; "Content-Type" = "application/json" } `
        -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 30
    $msg = $resp.choices[0].message.content
    if (-not $msg) { throw "Model returned empty content" }
    $msg = $msg.Trim()
} catch {
    Write-Output "AI generation failed: $_"
    exit 1
}

if (-not $msg) {
    Write-Output "AI returned empty message"
    exit 1
}

# 3. 清理并校验提交信息
$lines = @($msg -split "`r?`n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$subjectIndex = $lines.IndexOf(($lines | Where-Object { $_ -match '^【AI生成】' } | Select-Object -First 1))
if ($subjectIndex -lt 0) {
    Write-Error 'AI 输出缺少结构化标题：请使用【AI生成】类型【范围】更改内容描述'
    exit 1
}

$messageLines = $lines[$subjectIndex..($lines.Count - 1)]
$subject = $messageLines[0] -replace '^```(?:text|plaintext)?\s*', '' -replace '\s*```$', ''
$subject = $subject.Trim('"', "'").Trim()
$subjectPattern = '^【AI生成】(feat|fix|refactor|chore|docs|style|perf|test)【[^】]+】\S.*$'
if ($subject -notmatch $subjectPattern -or $subject.Length -gt 120) {
    Write-Error "AI 标题格式无效：$subject"
    exit 1
}

$bodyLines = @($messageLines | Select-Object -Skip 1 | Where-Object { $_ -notmatch '^```' })
$fullMsg = @($subject)
if ($bodyLines.Count -gt 0) {
    $fullMsg += ""
    $fullMsg += $bodyLines
}
$messageFile = Join-Path $env:TEMP ("lazygit-ai-commit-{0}.txt" -f ([Guid]::NewGuid().ToString('N')))
Set-Content -LiteralPath $messageFile -Value ($fullMsg -join "`r`n") -Encoding utf8
Write-Output "Commit message: $subject"

git commit -F $messageFile
$commitExitCode = $LASTEXITCODE
Remove-Item -LiteralPath $messageFile -Force -ErrorAction SilentlyContinue
if ($commitExitCode -eq 0) {
    Write-Output "Committed successfully."
} else {
    Write-Output "git commit failed (exit $commitExitCode)"
    exit $commitExitCode
}
