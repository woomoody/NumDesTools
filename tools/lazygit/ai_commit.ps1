#!/usr/bin/env pwsh
# AI 生成 commit message 并提交
# 1. 读取 staged diff（无 staged 则读 unstaged）
# 2. 调 LiteLLM 生成结构化提交信息
# 3. 校验格式后直接 git commit

$ErrorActionPreference = "Stop"

# UTF-8 编码
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# 最终要 git commit：等获焦刷新的 index.lock 释放再跑（避免白烧一次 LLM 调用后撞锁失败）
. (Join-Path $PSScriptRoot 'lg_git_lock.ps1')
$lockReady = Wait-GitIndexLock
if (-not $lockReady) { exit 1 }

# LiteLLM 暂停使用：保留代码以便以后恢复，但 Ctrl+A 不再等待网关/重试。
$ENABLE_LITELLM = $false
$LITELLM_URL = if ($env:LITELLM_URL) { $env:LITELLM_URL } else { "https://litellm.solotopia.net/v1/chat/completions" }
$LITELLM_KEY = $env:LITELLM_API_KEY
if (-not $LITELLM_KEY) {
    Write-Warning "未找到 LITELLM_API_KEY，将跳过 LiteLLM 并尝试 Codex ChatGPT 登录。"
}
$MODEL = "glm-5.3-flash"
$CODEX_TIMEOUT_SEC = 30
if ($env:LAZYGIT_CODEX_TIMEOUT_SEC -match '^\d+$') {
    $CODEX_TIMEOUT_SEC = [Math]::Min(300, [Math]::Max(5, [int]$env:LAZYGIT_CODEX_TIMEOUT_SEC))
}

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
        $extension = [System.IO.Path]::GetExtension($f).ToLowerInvariant()
        if ($extension -in @('.xlsx', '.xlsm', '.xls')) {
            # xlsx 的 diff driver 会启动 python-calamine 全表展开；提交标题不需要逐格内容。
            $summary = if ($staged) {
                git diff --cached --no-ext-diff --no-textconv --numstat -- $f
            } else {
                git diff --no-ext-diff --no-textconv --numstat -- $f
            }
            "Excel 文件变更（省略逐格 diff，避免阻塞）：$f [$summary]"
        } elseif ($staged) {
            git diff --cached --no-ext-diff --no-textconv -- $f
        } else {
            git diff --no-ext-diff --no-textconv -- $f
        }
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

# 截断超长 diff：保留头尾，避免后面的文件/表变更完全丢失
if ($diff.Length -gt 30000) {
    $headChars = 18000
    $tailChars = 11000
    $diff = $diff.Substring(0, $headChars) + "`n... (middle truncated) ...`n" + $diff.Substring($diff.Length - $tailChars)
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

# TypeSafe 式判定：独立判定 commit 类型，与 LLM 输出不一致时修正标题
# 引擎复用 LiteLLM 网关（无需额外账号）；无 key 时跳过；失败静默不影响提交
function Invoke-TypeSafeTypeCheck {
    param([string]$DiffText, [string]$Subject)
    if (-not $LITELLM_KEY) { return $Subject }
    try {
        $state = if ($DiffText.Length -gt 8000) { $DiffText.Substring(0, 8000) } else { $DiffText }
        $types = @("feat","fix","refactor","chore","docs","style","perf","test")
        $judgePrompt = @"
你是软件系统里的结构化判定器（judge）。根据 state 回答 questions。
只输出一个 JSON 对象：{ "commit_type": { "choice": "...", "probabilities": {...}, "confidence": 0..1 } }
规则：choice 必须是 options 之一；probabilities 给每个 option 的概率（0..1，总和约等于 1）；无法判断时概率均匀、confidence 低。
state =（一段 git diff）
$state
questions = {"commit_type": {"type": "choice", "options": ["feat","fix","refactor","chore","docs","style","perf","test"], "instructions": {"note": "根据 git diff 判断这次改动的最主要类型：feat=新功能；fix=缺陷修复；refactor=重构不改行为；chore=构建/工具/依赖；docs=文档；style=格式；perf=性能；test=测试。"}}}
"@
        $body = @{
            model = "deepseek-v4-flash"
            messages = @(@{ role = "user"; content = $judgePrompt })
            max_tokens = 300
            temperature = 0
        } | ConvertTo-Json -Depth 5
        $resp = Invoke-RestMethod -Uri $LITELLM_URL -Method POST `
            -Headers @{ "Authorization" = "Bearer $LITELLM_KEY"; "Content-Type" = "application/json" } `
            -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 30
        $raw = ($resp.choices[0].message.content -replace '^```(?:json)?\s*', '' -replace '\s*```$', '').Trim()
        $ans = ($raw | ConvertFrom-Json).commit_type
        $jevType = $ans.choice
        $conf = [double]$ans.confidence
        if ($jevType -and $conf -ge 0.6 -and $Subject -notmatch ('^【AI生成】' + $jevType + '【')) {
            $fixed = $Subject -replace '^【AI生成】[a-z]+(?=【)', ('【AI生成】' + $jevType)
            if ($fixed -ne $Subject) {
                Write-Host "[judge] type corrected: $jevType (confidence=$([math]::Round($conf,2)))"
                return $fixed
            }
        }
    } catch {
        # 判定失败不影响提交流程
    }
    return $Subject
}

# 生成消息（带重试），返回 @{ ok; msg; diag }；diag 由调用方在脚本层打印，避免污染返回流
function Get-AiCommitMessage([string]$model, [string]$diff, [int]$maxAttempts = 3) {
    $diag = @()
    $body = @{
        model = $model
        messages = @(@{ role = "user"; content = $prompt })
        max_tokens = 2000
    } | ConvertTo-Json -Depth 5

    for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
        try {
            $resp = Invoke-RestMethod -Uri $LITELLM_URL -Method POST `
                -Headers @{ "Authorization" = "Bearer $LITELLM_KEY"; "Content-Type" = "application/json" } `
                -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 30
            $raw = $resp.choices[0].message.content
            if (-not $raw) { throw "Model returned empty content" }
            $raw = $raw.Trim()
            $diag += "AI raw output (attempt $attempt): $raw"
        } catch {
            $diag += "AI generation failed (attempt $attempt): $_"
            continue
        }

        # 逐行清洗：剥代码围栏/引号/加粗/常见前缀，再找结构化标题
        $lines = @($raw -split "`r?`n" | ForEach-Object {
            $_.Trim() -replace '^```(?:text|plaintext|md|markdown)?\s*', '' -replace '\s*```$', '' -replace '^[#>*\-]+\s*', '' -replace '^["\''`]+', '' -replace '["\''`]+$', ''
        } | Where-Object { $_ })
        $subject = $lines | Where-Object { $_ -match '^【AI生成】(feat|fix|refactor|chore|docs|style|perf|test)【[^】]+】\S.*$' } | Select-Object -First 1
        if (-not $subject) {
            $subject = $lines | Where-Object { $_ -match '^【AI生成】' } | Select-Object -First 1
            if (-not $subject) {
                $diag += "AI output missing structured title (attempt $attempt), retrying..."
                continue
            }
            if ($attempt -lt $maxAttempts) {
                $diag += "AI title malformed (attempt $attempt), retrying... raw: $subject"
                continue
            }
            $diag += "AI title malformed but keeping last attempt output."
        }
        # TypeSafe Choice 二次校对 commit 类型（配置了 TypeSafeApiKey 才启用；失败静默跳过）
        $subject = Invoke-TypeSafeTypeCheck -DiffText $diff -Subject $subject

        if ($subject.Length -gt 120) {
            $diag += "AI title too long ($($subject.Length) chars, attempt $attempt), retrying..."
            continue
        }

        $subjectIndex = [array]::IndexOf($lines, $subject)
        $messageLines = $lines[$subjectIndex..($lines.Count - 1)]
        $fullMsg = @($messageLines[0])
        if ($messageLines.Count -gt 1) {
            $fullMsg += ""
            $fullMsg += $messageLines[1..($messageLines.Count - 1)]
        }
        return @{ ok = $true; msg = ($fullMsg -join "`n"); diag = $diag; model = $model }
    }
    return @{ ok = $false; msg = $null; diag = $diag; model = $model }
}

# LiteLLM 主模型和备用模型都失败时，使用 Codex CLI 的 ChatGPT 登录态。
# 只把 diff 放进 prompt；运行于空临时目录、read-only sandbox，不允许改仓库。
. (Join-Path $PSScriptRoot 'lg_codex_models.ps1')
function Get-CodexAiCommitMessage([string]$prompt, [int]$maxAttempts = 2, [string]$StatePath = '', [int]$TimeoutSeconds = 30) {
    $diag = @()
    $codex = Get-Command codex -ErrorAction SilentlyContinue
    if (-not $codex) {
        return @{ ok = $false; msg = $null; diag = @("找不到 codex CLI；请先安装并完成 ChatGPT 登录。"); model = "Codex ChatGPT auth" }
    }

    $tempRoot = [System.IO.Path]::GetFullPath([System.IO.Path]::GetTempPath()).TrimEnd([char[]]@('\', '/'))
    $tempDir = [System.IO.Path]::GetFullPath((Join-Path $tempRoot ("lazygit-codex-" + [Guid]::NewGuid().ToString("N"))))
    $tempLeaf = [System.IO.Path]::GetFileName($tempDir)
    if ([System.IO.Path]::GetDirectoryName($tempDir) -ine $tempRoot -or $tempLeaf -notmatch '^lazygit-codex-[0-9a-f]{32}$') {
        return @{ ok = $false; msg = $null; diag = @("Codex 临时目录校验失败。"); model = "Codex ChatGPT auth" }
    }

    try {
        New-Item -ItemType Directory -Path $tempDir | Out-Null
        if (-not $StatePath) { $StatePath = Join-Path $env:LOCALAPPDATA 'lazygit/codex-luna-state.json' }
        $codexHome = if ($env:CODEX_HOME) { [IO.Path]::GetFullPath($env:CODEX_HOME) } else { Join-Path $HOME '.codex' }
        $preferred = Get-CodexLunaPreference -StatePath $StatePath -CodexHome $codexHome
        $catalog = @(Get-CodexModelCatalog -CodexPath $codex.Source -WorkingDirectory $tempDir)
        $models = @(Select-CodexLunaModels -Models $catalog -PreferredModel $preferred)
        if ($models.Count -eq 0) {
            $diag += "Codex 当前模型目录没有可用 Luna；未擅自改用其他系列模型。"
            return @{ ok = $false; msg = $null; diag = $diag; model = "Codex ChatGPT auth" }
        }
        $diag += "Codex Luna 自动候选：$($models -join ', ')"
        foreach ($model in $models) {
            $modelUnavailable = $false
            for ($attempt = 1; $attempt -le $maxAttempts; $attempt++) {
                $outputFile = Join-Path $tempDir ("last-message-{0}.txt" -f [guid]::NewGuid().ToString('N'))
                $codexPrompt = $prompt
                if ($attempt -gt 1) {
                    $codexPrompt += "`n`n上次输出未通过格式校验。请严格遵守上面的标题格式，只输出最终提交信息，不要调用工具或修改文件。"
                }
                $codexArgs = @(
                    "exec",
                    "--ignore-user-config",
                    "--ephemeral",
                    "--sandbox", "read-only",
                    "--skip-git-repo-check",
                    "--color", "never",
                    "--model", $model,
                    "--cd", $tempDir,
                    "--output-last-message", $outputFile,
                    "-"
                )
                $run = Invoke-CodexCommitAttempt -CodexPath $codex.Source -CodexArgs $codexArgs -Prompt $codexPrompt -TimeoutSeconds $TimeoutSeconds
                if ($run.exitCode -ne 0) {
                    $kind = Get-CodexFailureKind -Output $run.output
                    if ($kind -eq 'timeout') {
                        $diag += "Codex $model 请求超过 ${TimeoutSeconds}s，已终止本次请求；不会继续无限等待。"
                        # 当前模型慢不等于登录失效；继续尝试目录中的下一个 Luna。
                        $modelUnavailable = $true
                        break
                    }
                    if ($kind -eq 'auth') {
                        $diag += "Codex 登录可能已过期；请运行 codex login status 检查，必要时 codex login 重新授权。"
                        return @{ ok = $false; msg = $null; diag = $diag; model = "Codex ChatGPT auth ($model)" }
                    }
                    if ($kind -eq 'model') {
                        $diag += "Codex 模型 $model 不可用；改试目录中的其他 Luna（新版本优先）。"
                        $modelUnavailable = $true
                        break
                    }
                    $diag += "Codex $model 请求失败（尝试 $attempt，退出码 $($run.exitCode)）；不是已识别的模型不可用错误，不盲目切换型号。"
                    continue
                }
                if (-not (Test-Path -LiteralPath $outputFile -PathType Leaf)) {
                    $diag += "Codex 未生成最终消息文件（尝试 $attempt）。"
                    continue
                }
                $raw = (Get-Content -LiteralPath $outputFile -Raw -Encoding UTF8).Trim()
                if (-not $raw) {
                    $diag += "Codex 返回空内容（尝试 $attempt）。"
                    continue
                }
                $lines = @($raw -split "`r?`n" | ForEach-Object {
                    $_.Trim() -replace '^```(?:text|plaintext|md|markdown)?\s*', '' -replace '\s*```$', '' -replace '^[#>*\-]+\s*', '' -replace '^["\''`]+', '' -replace '["\''`]+$', ''
                } | Where-Object { $_ })
                $subject = $lines | Where-Object { $_ -match '^【AI生成】(feat|fix|refactor|chore|docs|style|perf|test)【[^】]+】\S.*$' } | Select-Object -First 1
                if (-not $subject) {
                    $subject = $lines | Where-Object { $_ -match '^【AI生成】' } | Select-Object -First 1
                    if (-not $subject -or $attempt -lt $maxAttempts) {
                        $diag += "Codex 输出未通过结构化标题校验（尝试 $attempt），重试中。"
                        continue
                    }
                    $diag += "Codex 标题格式不完整，保留最后一次输出。"
                }
                if ($subject.Length -gt 120) {
                    $diag += "Codex 标题过长（$($subject.Length) 字符，尝试 $attempt），重试中。"
                    continue
                }
                $subjectIndex = [array]::IndexOf($lines, $subject)
                $messageLines = $lines[$subjectIndex..($lines.Count - 1)]
                $fullMsg = @($messageLines[0])
                if ($messageLines.Count -gt 1) {
                    $fullMsg += ""
                    $fullMsg += $messageLines[1..($messageLines.Count - 1)]
                }
                try {
                    Set-CodexLunaPreference -StatePath $StatePath -CodexHome $codexHome -Model $model -Models $models
                } catch { $diag += "Codex 已成功生成标题，但未能保存模型偏好；下次重新发现。" }
                return @{ ok = $true; msg = ($fullMsg -join "`n"); diag = $diag; model = "Codex ChatGPT auth ($model)" }
            }
            if (-not $modelUnavailable) { break }
        }
    } catch {
        $diag += "Codex ChatGPT 登录回退初始化失败：$($_.Exception.Message)"
    } finally {
        # 仅删除本函数创建、且父目录和随机名称均校验过的临时目录。
        if ((Test-Path -LiteralPath $tempDir -PathType Container) -and
            [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($tempDir)) -ieq $tempRoot -and
            [System.IO.Path]::GetFileName($tempDir) -match '^lazygit-codex-[0-9a-f]{32}$') {
            Remove-Item -LiteralPath $tempDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    return @{ ok = $false; msg = $null; diag = $diag; model = "Codex ChatGPT auth" }
}

$result = @{ ok = $false; msg = $null; diag = @(); model = $MODEL }
if ($ENABLE_LITELLM -and $LITELLM_KEY) {
    $result = Get-AiCommitMessage -model $MODEL -diff $diff
    foreach ($d in $result.diag) { Write-Output $d }
    if (-not $result.ok) {
        $fallbackModel = "gpt-5.6-luna"
        Write-Warning "主模型（$MODEL）不可用，已重试 3 次；切换备用模型 $fallbackModel。"
        $result = Get-AiCommitMessage -model $fallbackModel -diff $diff
        foreach ($d in $result.diag) { Write-Output $d }
    }
} else {
    Write-Warning "LiteLLM 已暂停，直接使用 Codex CLI 的 ChatGPT 登录态。"
}

if (-not $result.ok) {
    Write-Warning "使用 Codex CLI 的 ChatGPT 登录态生成提交信息。"
    $result = Get-CodexAiCommitMessage -prompt $prompt -TimeoutSeconds $CODEX_TIMEOUT_SEC
    foreach ($d in $result.diag) { Write-Output $d }
    if (-not $result.ok) {
        Write-Error "AI 生成失败：LiteLLM 与 Codex ChatGPT 登录回退均未得到有效提交标题；Codex 登录可能已过期，请运行 codex login status 检查，必要时运行 codex login 重新授权；未提交更改。"
        exit 1
    }
}
$fullMsg = $result.msg
$subject = ($fullMsg -split "`n")[0]

$messageFile = Join-Path $env:TEMP ("lazygit-ai-commit-{0}.txt" -f ([Guid]::NewGuid().ToString('N')))
Set-Content -LiteralPath $messageFile -Value ($fullMsg -replace "`n", "`r`n") -Encoding utf8
Write-Output "AI source: $($result.model)"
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
