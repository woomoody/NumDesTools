#!/usr/bin/env pwsh

# UTF-8 编码（修复中文乱码）
$OutputEncoding = New-Object System.Text.UTF8Encoding $false
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$env:LESSCHARSET = 'utf-8'

$path = $args[0]
$old  = $args[1]
$unused = $args[2]
$unused2 = $args[3]
$new  = $args[4]
# git diff --no-index（lazygit 预览新增文件）第 1 个参数是 nul 或 /dev/null，用新文件路径判断类型
if ($path -ieq 'nul' -or $path -eq '/dev/null') { $path = $new }
$cols = if ($env:LAZYGIT_COLUMNS) { $env:LAZYGIT_COLUMNS } else { 120 }
# 与 .cmd 一致：只有 Excel 工作簿走 textconv/快照，其余一律按文本（真二进制 git 自己会报 Binary files differ）
$isText = $path -notmatch '(?i)\.(xlsx|xlsm|xls)$'
$cacheDir = Join-Path $env:TEMP 'lazygit-pager'
if (-not (Test-Path $cacheDir)) { New-Item -ItemType Directory -Path $cacheDir -Force | Out-Null }

# Excel may deny all shared reads while a workbook is open.  Diff the saved
# workbook snapshot instead of handing the locked path directly to git.
$diffOld = $old
$diffNew = $new
$snapshotFiles = [System.Collections.Generic.List[string]]::new()
if (-not $isText) {
  function New-XlsxSnapshot([string]$source) {
    if (-not (Test-Path -LiteralPath $source)) { return $source }
    $snapshot = Join-Path $cacheDir (([IO.Path]::GetFileName($source)) + '.' + [Guid]::NewGuid().ToString('N') + '.xlsx')
    try {
      Copy-Item -LiteralPath $source -Destination $snapshot -ErrorAction Stop
      $snapshotFiles.Add($snapshot)
      return $snapshot
    } catch {
      try {
        Add-Type -AssemblyName Microsoft.VisualBasic
        $excel = [Microsoft.VisualBasic.Interaction]::GetObject($null, 'Excel.Application')
        $workbook = @($excel.Workbooks) | Where-Object {
          try { [IO.Path]::GetFullPath($_.FullName) -ieq [IO.Path]::GetFullPath($source) } catch { $false }
        } | Select-Object -First 1
        if ($null -eq $workbook) { throw }
        $workbook.SaveCopyAs($snapshot)
        $snapshotFiles.Add($snapshot)
        return $snapshot
      } catch {
        if (Test-Path -LiteralPath $snapshot) { Remove-Item -LiteralPath $snapshot -Force -ErrorAction SilentlyContinue }
        return $source
      }
    }
  }
  $diffOld = New-XlsxSnapshot $old
  $diffNew = New-XlsxSnapshot $new
}

# 内容指纹缓存，避免同大小文件误命中旧 diff。
function Get-Fingerprint($f) {
  if (-not (Test-Path -LiteralPath $f)) { return 'NA' }
  try { return (Get-FileHash -LiteralPath $f -Algorithm SHA256).Hash.Substring(0,16) }
  catch { return (Get-Item -LiteralPath $f).Length }
}
$cFile = Join-Path $cacheDir ("$($path -replace '[/\\]','_')_$(Get-Fingerprint $diffOld)_$(Get-Fingerprint $diffNew)_$cols.out")
if (Test-Path -LiteralPath $cFile) {
  [Console]::Out.Write([System.IO.File]::ReadAllText($cFile))
  foreach ($snapshot in $snapshotFiles) { Remove-Item -LiteralPath $snapshot -Force -ErrorAction SilentlyContinue }
  return
}

# ponytail: Job Object 的 C# P/Invoke 源码。仅在 cache-miss 时才会用到（下面编译成 DLL 缓存）。
# 结构体布局严格对齐 Win32 JOBOBJECT_EXTENDED_LIMIT_INFORMATION，改字段顺序/类型会破坏偏移。
$jobSrc = @'
using System;
using System.Runtime.InteropServices;
public static class JobKill {
  [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
  static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string lpName);
  [DllImport("kernel32.dll", SetLastError = true)]
  [return: MarshalAs(UnmanagedType.Bool)]
  static extern bool SetInformationJobObject(IntPtr hJob, int infoClass, IntPtr lpInfo, uint cbInfo);
  [DllImport("kernel32.dll", SetLastError = true)]
  [return: MarshalAs(UnmanagedType.Bool)]
  static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);

  [StructLayout(LayoutKind.Sequential)]
  struct JOBOBJECT_BASIC_LIMIT_INFORMATION {
    public long PerProcessUserTimeLimit;
    public long PerJobUserTimeLimit;
    public uint LimitFlags;
    public UIntPtr MinimumWorkingSetSize;
    public UIntPtr MaximumWorkingSetSize;
    public uint ActiveProcessLimit;
    public UIntPtr Affinity;
    public uint PriorityClass;
    public uint SchedulingClass;
  }
  [StructLayout(LayoutKind.Sequential)]
  struct IO_COUNTERS {
    public ulong ReadOperationCount, WriteOperationCount, OtherOperationCount;
    public ulong ReadTransferCount, WriteTransferCount, OtherTransferCount;
  }
  [StructLayout(LayoutKind.Sequential)]
  struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION {
    public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
    public IO_COUNTERS IoInfo;
    public UIntPtr ProcessMemoryLimit;
    public UIntPtr JobMemoryLimit;
    public UIntPtr PeakProcessMemoryUsed;
    public UIntPtr PeakJobMemoryUsed;
  }

  const int JobObjectExtendedLimitInformation = 9;
  const uint JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000;

  public static IntPtr Create() {
    IntPtr h = CreateJobObject(IntPtr.Zero, null);
    if (h == IntPtr.Zero) return IntPtr.Zero;
    var ext = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
    ext.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
    int sz = Marshal.SizeOf(typeof(JOBOBJECT_EXTENDED_LIMIT_INFORMATION));
    IntPtr p = Marshal.AllocHGlobal(sz);
    try {
      Marshal.StructureToPtr(ext, p, false);
      if (!SetInformationJobObject(h, JobObjectExtendedLimitInformation, p, (uint)sz)) return IntPtr.Zero;
    } finally { Marshal.FreeHGlobal(p); }
    return h;
  }
  public static bool Assign(IntPtr job, IntPtr proc) { return AssignProcessToJobObject(job, proc); }
}
'@

# ponytail: 并发闸——独占文件锁，同一时刻只 1 个 pager 跑 diff 管线。
# 其余实例排队最多 ~2s，抢不到就空输出返回（不 spawn git/delta/python），
# 从根上压住 lazygit 多轮渲染重叠扇出几十个 git 进程的问题。
# 全局单锁=天花板：不同文件也串行（上限 1 个并发 diff）；
# 若要不同文件并发可改 per-key 锁，但那正是堆积来源，故保持全局。
# 进程异常退出时 OS 自动释放句柄，不留死锁。
$lockPath = Join-Path $cacheDir 'pager.lock'
$acquired = $false
$lock     = $null
$deadline = (Get-Date).AddSeconds(2)
while ((Get-Date) -lt $deadline) {
  try {
    $lock = [System.IO.File]::Open($lockPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    $acquired = $true; break
  } catch { Start-Sleep -Milliseconds 80 }
}
if (-not $acquired) {
  # 不因锁竞争丢失 diff：降级为无锁执行，避免 lazygit 面板出现空白。
  $lock = $null
}

try {
  # 抢到锁后再查一次缓存：排队期间前一个实例可能已落盘同内容缓存
  if (Test-Path -LiteralPath $cFile) {
    [Console]::Out.Write([System.IO.File]::ReadAllText($cFile))
    return
  }

  # ponytail: Job Object 绑 git 子树——这是治本。pager(pwsh) 进程一死（正常退出，或被
  # lazygit 用 Stop-Process/TerminateProcess 从外部强杀），OS 关闭其持有的 job 句柄即触发
  # KILL_ON_JOB_CLOSE，连带杀掉 job 内 git 及其 textconv python 子进程树 —— 孤儿从根上不再产生。
  # 这是唯一在“父进程被强杀”后仍生效的清理：强杀不跑任何用户态代码（15s taskkill 也就跑不到），
  # 但 OS 一定会关句柄。P/Invoke 编译成 DLL 缓存到 cacheDir，首次 ~460ms、之后 ~110ms，
  # 且只在 cache-miss 路径（本就要跑数秒 git+delta）付出，cache-hit 完全不碰。
  # job 建不起来（罕见）就退化为仅靠下面的 15s taskkill，绝不阻断 pager。
  $hJob = [IntPtr]::Zero
  if (-not $isText) {
    try {
      $dll = Join-Path $cacheDir 'JobKill.dll'
      if (-not (Test-Path -LiteralPath $dll)) { Add-Type -TypeDefinition $jobSrc -OutputAssembly $dll }
      Add-Type -Path $dll
      $hJob = [JobKill]::Create()
    } catch { $hJob = [IntPtr]::Zero }
  }

# 进程内只保留核心管线：PowerShell 本身、Add-Type/Job Object 和 delta 进程都很重。
# 对文本/Unity YAML 直接用 Git diff 的 ANSI 输出，避免再启动 delta；xlsx 仍走 delta/textconv。
if ($isText) {
  $da = @('-c','diff.text.textconv=','-c','diff.text.cachetextconv=false','diff','--no-index','--no-ext-diff','--color=always',$old,$new)
} else {
  $da = @('diff','--no-index','--no-ext-diff','--color=always',$diffOld,$diffNew)
}
  $gitOut = $null
  $p = $null
  try {
    $p = [System.Diagnostics.Process]::new()
    $p.StartInfo.FileName = 'git'
    foreach($a in $da){ $p.StartInfo.ArgumentList.Add($a) }
    $p.StartInfo.UseShellExecute = $false
    $p.StartInfo.RedirectStandardOutput = $true
    $p.StartInfo.RedirectStandardError = $true
    $p.StartInfo.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    $p.StartInfo.StandardErrorEncoding = [System.Text.Encoding]::UTF8
    $p.Start() | Out-Null
    # ponytail: 紧跟 Start 立即 assign —— git 此刻尚未解析完参数/触发 textconv，窗口仅微秒，
    # 足以在 git spawn python 前把它纳入 job。零窗口需 CREATE_SUSPENDED+ResumeThread（整套
    # CreateProcess P/Invoke），收益不抵复杂度，故取“起后即绑”。
    if ($hJob -ne [IntPtr]::Zero) { [void][JobKill]::Assign($hJob, $p.Handle) }
    # 异步排空 stdout 防管道死锁，主线程只等进程退出
    $task = $p.StandardOutput.ReadToEndAsync()
    $errTask = $p.StandardError.ReadToEndAsync()
    if (-not $p.WaitForExit(15000)) {
      # ponytail: 超时杀进程树——/T 连同 textconv 的 python 子进程一并清掉。
      # 这是“pager 还活着但某次 diff 卡住”的兜底（限时长、保响应）；被强杀的场景由上面的 Job 兜。
      taskkill /PID $p.Id /T /F 2>$null | Out-Null
    }
    $task.Wait(3000) | Out-Null
    $errTask.Wait(3000) | Out-Null
    if ($task.IsCompleted) { $gitOut = $task.Result }
    if ([string]::IsNullOrEmpty($gitOut) -and $errTask.IsCompleted -and $errTask.Result) { $gitOut = $errTask.Result }
  } catch { $gitOut = $null } finally { if ($p) { $p.Dispose() } }

  # 超时/失败：空输出，不落缓存，下轮重试（缓存不缓存失败结果）
  if ([string]::IsNullOrEmpty($gitOut)) { return }

  # LazyGit may inherit an older PATH than an interactive shell. Prefer the
  # stable WinGet link, then fall back to PATH for other installations.
  $deltaExe = Join-Path $env:LOCALAPPDATA 'Microsoft\WinGet\Links\delta.exe'
  if (-not (Test-Path -LiteralPath $deltaExe -PathType Leaf)) {
    $deltaCommand = Get-Command delta -CommandType Application -ErrorAction SilentlyContinue
    if (-not $deltaCommand) {
      [Console]::Error.WriteLine('lazygit-pager: delta not found in WinGet Links or PATH')
      exit 1
    }
    $deltaExe = $deltaCommand.Source
  }
  if ($isText) {
    $cacheOut = (($gitOut | & $deltaExe --pager=never --width=$cols --word-diff-regex='.') -join "`n")
  } else {
    $body = $gitOut.Replace($diffOld, $path).Replace($diffNew, $path)
    $cacheOut = (($body | & $deltaExe --pager=never --width=$cols) -join "`n")
  }
  if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
  [Console]::Out.Write($cacheOut)
  [System.IO.File]::WriteAllText($cFile, $cacheOut, (New-Object System.Text.UTF8Encoding $false))
}
finally {
  if ($lock) { $lock.Dispose() }
  foreach ($snapshot in $snapshotFiles) { Remove-Item -LiteralPath $snapshot -Force -ErrorAction SilentlyContinue }
}
