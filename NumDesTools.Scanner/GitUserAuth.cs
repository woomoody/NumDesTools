using LibGit2Sharp;

namespace NumDesTools.Scanner;

/// <summary>
/// Scanner 使用授权（对齐插件 NumDesAddIn.CheckRes 的语义）：
///   - 当前目录在 git 仓库内时，查 "cent" 的最近提交距今是否 > 20 天
///   - 超期 → 弹 WPF 密码框（密码表与插件完全一致），通过才放行
///   - 不在仓库内 / git 异常 → 放行（与插件 catch 行为一致）
/// </summary>
public static class GitUserAuth
{
    private const string LicensedUser = "cent";
    private const int MaxIdleDays = 20;

    /// <summary>授权检查入口。返回 false 时调用方必须立即退出（非 0 退出码）。</summary>
    public static bool EnsureAuthorized()
    {
        try
        {
            var repoRoot = FindGitRoot();
            if (repoRoot == null)
                return true; // 不在仓库内 → 放行（与插件一致）

            GlobalSettings.SetOwnerValidation(false);
            var (delta, _) = SvnGitTools.GetLastCommitDelta(LicensedUser, repoRoot);
            if (delta.Days <= MaxIdleDays)
                return true;

            // 超期 → 密码验证
            var password = ShowPasswordDialog();
            if (string.IsNullOrEmpty(password))
            {
                Console.Error.WriteLine("[auth] 密码输入已取消");
                return false;
            }
            if (!ValidatePassword(password))
            {
                Console.Error.WriteLine("[auth] 密码错误！");
                return false;
            }
            Console.WriteLine("[auth] 密码验证成功");
            return true;
        }
        catch (Exception ex)
        {
            PluginLog.Write($"[GitUserAuth] 验证异常，跳过（{ex.Message}）");
            return true; // 异常不阻塞正常使用（与插件一致）
        }
    }

    /// <summary>从当前目录向上找 .git 目录。</summary>
    private static string? FindGitRoot()
    {
        var dir = new DirectoryInfo(Directory.GetCurrentDirectory());
        while (dir != null)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, ".git")))
                return dir.FullName;
            dir = dir.Parent;
        }
        return null;
    }

    private static string ShowPasswordDialog()
    {
        string result = string.Empty;
        var t = new System.Threading.Thread(() =>
        {
            var dlg = new SimplePasswordDialog("超期使用验证 — 请输入密码");
            dlg.ShowDialog();
            result = dlg.Password;
        });
        t.SetApartmentState(System.Threading.ApartmentState.STA);
        t.Start();
        t.Join();
        return result;
    }

    private static bool ValidatePassword(string input) =>
        GetPasswordsForDay(DateTime.Now.DayOfWeek).Contains(input);

    /// <summary>按星期几的有效密码表（与插件 NumDesAddIn.Auth 保持一致，改动需两处同步）。</summary>
    private static List<string> GetPasswordsForDay(DayOfWeek day) =>
        day switch
        {
            DayOfWeek.Monday => new() { "9527", "1+9" },
            DayOfWeek.Tuesday => new() { "9527", "2+8", "2+2+6" },
            DayOfWeek.Wednesday => new() { "9527", "3+7", "3+2+5", "3+3+2+2" },
            DayOfWeek.Thursday => new() { "9527", "4+6", "4+2+4", "4+3+2+1", "4+4+1+1+0" },
            DayOfWeek.Friday => new() { "9527", "5+5", "5+2+3", "5+3+1+1", "5+4+1+0+0" },
            DayOfWeek.Saturday => new() { "9527", "6", "999", "周六不加班" },
            DayOfWeek.Sunday => new() { "9527", "烈士", "000000" },
            _ => new() { "9527" },
        };
}
