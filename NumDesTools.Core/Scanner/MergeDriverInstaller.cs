using Microsoft.Win32;

namespace NumDesTools.Scanner;

/// <summary>
/// Scanner 自安装/更新/卸载（merge driver 分发）。
///
/// 设计复刻 1c009d2（2026-07-21 曾 revert，本次为 xlsx merge driver 分发复活）：
///   安装 = 双击（无参数）或 --install-merge-driver：
///     1. 拷贝自身到固定路径 %LOCALAPPDATA%\NumDesTools\Scanner\NumDesTools.Scanner.exe
///     2. git config --global 写 merge.xlsx.driver / merge.xlsx.name
///     3. 打印自检结果（driver 路径 + git config 回读）
///   更新 = exe 更新后再双击一次（覆盖，路径不变 → git config 不用重配）
///   卸载 = --uninstall-merge-driver：删安装目录；--purge-config 才清 git config
///
/// git 侧使用前提（安装器不碰，进版本库共享）：
///   .gitattributes:  *.xlsx merge=xlsx
/// </summary>
public static class MergeDriverInstaller
{
    private static readonly string InstallDir =
        Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "NumDesTools", "Scanner"
        );
    private static readonly string InstallExePath = Path.Combine(InstallDir, "NumDesTools.Scanner.exe");

    public static int Run(string[] args)
    {
        if (args.Contains("--install-merge-driver") || args.Length == 0)
            return Install();
        if (args.Contains("--uninstall-merge-driver"))
            return Uninstall(purgeConfig: args.Contains("--purge-config"));
        if (args.Contains("--merge-driver-status"))
            return Status();
        if (args.Contains("--version"))
        {
            Console.WriteLine(
                "NumDesTools.Scanner (xlsx merge driver) 版本 "
                    + typeof(MergeDriverInstaller).Assembly.GetName().Version?.ToString(3)
            );
            return 0;
        }
        return 2;
    }

    public static string DriverCommand =>
        $"{Quote(ToPosixPath(InstallExePath))} --merge-driver %O %A %B %P";

    /// <summary>git 的 driver 命令经 POSIX shell 执行，路径必须用正斜杠（反斜杠被当转义吃掉）。</summary>
    private static string ToPosixPath(string path) => path.Replace('\\', '/');

    private static int Install()
    {
        var self = System.Reflection.Assembly.GetExecutingAssembly().Location;
        if (string.IsNullOrEmpty(self) || !File.Exists(self))
        {
            // 单文件发布时 Location 可能为空，回退到进程可执行文件
            self = System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName ?? "";
        }
        if (string.IsNullOrEmpty(self) || !File.Exists(self))
        {
            Console.Error.WriteLine("[install] 无法定位自身 exe");
            return 2;
        }
        self = Path.GetFullPath(self);

        // 已在安装位置运行 → 跳过拷贝（避免自我覆盖失败）
        if (!PathsEqual(self, InstallExePath))
        {
            Directory.CreateDirectory(InstallDir);
            var dest = InstallExePath + ".new";
            File.Copy(self, dest, overwrite: true);
            // Windows 不允许覆盖正在运行的 exe，先拷 .new 再替换（若目标被锁则提示）
            try
            {
                File.Copy(InstallExePath, InstallExePath + ".bak", overwrite: true);
            }
            catch (FileNotFoundException) { /* 首次安装无旧版 */ }
            catch (IOException) { }
            try
            {
                File.Replace(dest, InstallExePath, InstallExePath + ".old.bak");
            }
            catch (FileNotFoundException)
            {
                File.Move(dest, InstallExePath);
            }
        }

        var exe = Quote(InstallExePath);
        var ok1 = GitConfigSet("merge.xlsx.driver", $"{ToPosixPath(exe)} --merge-driver %O %A %B %P");
        var ok2 = GitConfigSet("merge.xlsx.name", "xlsx 三方按 key 合并 (NumDesTools Scanner)");

        Console.WriteLine($"[install] exe   : {InstallExePath}");
        Console.WriteLine($"[install] driver: merge.xlsx.driver = {DriverCommand}");
        Console.WriteLine($"[install] name  : merge.xlsx.name  = {(ok2 ? "written" : "FAILED")}");
        Console.WriteLine(
            ok1 && ok2
                ? "[install] 完成。仓库侧还需 .gitattributes:  *.xlsx merge=xlsx"
                : "[install] 部分失败，请检查 git 是否可用"
        );

        // git 2.54+ 默认 ort 策略对 binary 文件不调用 custom merge driver（实测），
        // 必须在仓库级用 recursive 策略才生效。提示用户（仓库策略进 .gitattributes 所在仓，不进 global）。
        Console.WriteLine(
            "[install] 注意: git 2.54+ 默认 ort 策略对二进制文件不调用 custom driver，\n"
                + "          需在配置仓库执行: git config merge.strategy recursive"
        );
        Console.WriteLine(
            "[install] 仓库侧 .gitattributes / merge.strategy 配置与验证方法，见 docs/scanner-git-gui-setup.md §1.0"
        );
        return ok1 && ok2 ? 0 : 1;
    }

    private static int Uninstall(bool purgeConfig)
    {
        var selfExe = System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName ?? "";
        var runningFromInstallDir = !string.IsNullOrEmpty(selfExe)
            && PathsEqual(selfExe, InstallExePath);

        if (Directory.Exists(InstallDir))
        {
            if (runningFromInstallDir)
            {
                // 正从安装目录运行：Windows 不允许删除运行中的 exe。
                // 先把自己挪到 %TEMP%，再用 cmd 延迟清掉安装目录。
                var selfCopy = Path.Combine(Path.GetTempPath(), "NumDesScanner_uninstall_" + Guid.NewGuid().ToString("N")[..8] + ".exe");
                try
                {
                    File.Copy(selfExe, selfCopy, overwrite: true);
                }
                catch (IOException ex)
                {
                    Console.Error.WriteLine($"[uninstall] 无法暂存自身（{ex.Message}），请手动删除 {InstallDir}");
                    return 1;
                }
                var psi = new System.Diagnostics.ProcessStartInfo(
                    "cmd.exe",
                    $"/c ping -n 2 127.0.0.1 > nul & rd /s /q \"{InstallDir}\" & del /q \"{selfCopy}\""
                )
                {
                    CreateNoWindow = true,
                    UseShellExecute = false,
                };
                System.Diagnostics.Process.Start(psi);
                Console.WriteLine($"[uninstall] 安装目录将在 1 秒后删除（当前从该目录运行，已延迟）：{InstallDir}");
            }
            else
            {
                try
                {
                    Directory.Delete(InstallDir, recursive: true);
                    Console.WriteLine($"[uninstall] 已删除 {InstallDir}");
                }
                catch (IOException ex)
                {
                    Console.Error.WriteLine($"[uninstall] 删除失败（可能正在运行）: {ex.Message}");
                    return 1;
                }
                catch (UnauthorizedAccessException ex)
                {
                    Console.Error.WriteLine($"[uninstall] 删除失败（权限不足）: {ex.Message}");
                    return 1;
                }
            }
        }
        else
        {
            Console.WriteLine("[uninstall] 未找到安装目录（本来就未安装）");
        }

        if (purgeConfig)
        {
            GitConfigUnset("merge.xlsx.driver");
            GitConfigUnset("merge.xlsx.name");
            Console.WriteLine("[uninstall] git config 已清除");
        }
        else
        {
            Console.WriteLine("[uninstall] git config 保留（加 --purge-config 可一并清除）");
        }
        return 0;
    }

    private static int Status()
    {
        Console.WriteLine($"exe installed : {(File.Exists(InstallExePath) ? "yes" : "no")}  {InstallExePath}");
        var driver = GitConfigGet("merge.xlsx.driver");
        var name = GitConfigGet("merge.xlsx.name");
        Console.WriteLine($"merge.driver  : {driver ?? "(unset)"}");
        Console.WriteLine($"merge.name    : {name ?? "(unset)"}");
        var installed = File.Exists(InstallExePath) && driver != null && driver.Contains("NumDesTools.Scanner");
        Console.WriteLine(installed ? "[status] OK" : "[status] NOT READY");
        return installed ? 0 : 1;
    }

    // ── git config 原子写入（--replace-all 防重复条目）──
    private static bool GitConfigSet(string key, string value)
    {
        var (ok, _) = Git($"config --global --replace-all {key} {Quote(value)}");
        return ok;
    }
    private static void GitConfigUnset(string key) => Git($"config --global --unset-all {key}");
    private static string? GitConfigGet(string key)
    {
        var (ok, output) = Git($"config --global --get {key}");
        return ok ? output.Trim() : null;
    }

    private static (bool Ok, string Output) Git(string arguments)
    {
        try
        {
            var psi = new System.Diagnostics.ProcessStartInfo("git", arguments)
            {
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
            };
            using var p = System.Diagnostics.Process.Start(psi)!;
            var output = p.StandardOutput.ReadToEnd() + p.StandardError.ReadToEnd();
            p.WaitForExit(10000);
            return (p.ExitCode == 0, output);
        }
        catch (Exception ex)
        {
            return (false, ex.Message);
        }
    }

    private static string Quote(string s) =>
        s.Contains(' ') ? $"\"{s}\"" : s;

    private static bool PathsEqual(string a, string b) =>
        string.Equals(
            Path.GetFullPath(a).TrimEnd(Path.DirectorySeparatorChar),
            Path.GetFullPath(b).TrimEnd(Path.DirectorySeparatorChar),
            StringComparison.OrdinalIgnoreCase
        );
}
