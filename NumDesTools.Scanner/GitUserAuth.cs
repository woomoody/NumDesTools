using LibGit2Sharp;

namespace NumDesTools.Scanner;

/// <summary>
/// Scanner 使用授权（对齐插件 NumDesAddIn.CheckRes 的语义）：
///   - 当前目录在 git 仓库内时，查 "cent" 的最近提交距今是否 > 20 天
///   - 超期 → 非交互拒绝；显式交互才弹 WPF 密码框，通过才放行
///   - 不在仓库内仍按原规则放行；验证异常拒绝，避免失败冒充授权
/// </summary>
public static class GitUserAuth
{
    private const string LicensedUser = "cent";
    private const int MaxIdleDays = 20;

    /// <summary>授权检查入口；默认禁止弹窗。返回 false 时调用方必须立即非 0 退出。</summary>
    public static bool EnsureAuthorized(bool allowInteractive = false)
        => EnsureAuthorized(allowInteractive, () =>
        {
            var repoRoot = SvnGitTools.FindGitRoot(Directory.GetCurrentDirectory());
            if (repoRoot == null)
                return false; // 原有规则：不在仓库内不要求密码。
            GlobalSettings.SetOwnerValidation(false);
            var (delta, _) = SvnGitTools.GetLastCommitDelta(LicensedUser, repoRoot);
            return delta.Days > MaxIdleDays;
        }, ShowPasswordDialog, ValidatePassword);

    // Dependency seam keeps tests away from real Git state, password tables and WPF.
    internal static bool EnsureAuthorized(bool allowInteractive, Func<bool> requiresPassword,
        Func<string> prompt, Func<string, bool> validate)
    {
        try
        {
            if (!requiresPassword())
                return true;
            if (!allowInteractive)
            {
                Console.Error.WriteLine("[auth] Authorization required; non-interactive mode cannot prompt. Retry explicitly with --interactive or a GUI command.");
                return false;
            }
            var password = prompt();
            if (string.IsNullOrEmpty(password))
            {
                Console.Error.WriteLine("[auth] 密码输入已取消");
                return false;
            }
            if (!validate(password))
            {
                Console.Error.WriteLine("[auth] 密码错误！");
                return false;
            }
            Console.WriteLine("[auth] 密码验证成功");
            return true;
        }
        catch (Exception ex)
        {
            // Failed verification is not authorization. Do not log password/provider error contents.
            Console.Error.WriteLine($"[auth] Authorization check failed ({ex.GetType().Name}); access denied.");
            return false;
        }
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
