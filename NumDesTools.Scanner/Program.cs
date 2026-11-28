using System.Runtime.ExceptionServices;
using System.Text;
using NumDesTools.Activity;
using NumDesTools.Config;
using NumDesTools.ExcelToLua;
using OfficeOpenXml;

namespace NumDesTools.Scanner;

/// <summary>
/// 入口。命令行参数与 Python 版本一致：
///   --all      全量扫描需求，分析完即退出
///   --bugs     缺陷分析模式
///   --review   仅执行知识回读
///   --release  发布模式（可写入飞书）
///   --confirm  自动确认写入（跳过交互）
///   --item X,Y 指定工作项ID
/// </summary>
internal class Program
{
    /// <summary>Pure argument/auth gate: no config, Git, EPPlus, network or command execution here.</summary>
    internal static int? PrepareInvocation(string[] args, bool interactiveConsole,
        Func<bool, bool> authorize, out string[] commandArgs)
    {
        commandArgs = args;
        var commands = new Dictionary<string, (int Min, int Max)>(StringComparer.Ordinal)
        {
            ["--version"] = (0, 0), ["--merge-driver-status"] = (0, 0),
            ["--conflict-gui"] = (2, 3), ["--auto-resolve"] = (0, 0),
            ["--export-lua"] = (0, 2), ["--conflict-manager"] = (0, 0),
            ["--conflict-manager-tui"] = (0, 0), ["--conflict-semantic-noop"] = (0, 0),
            ["--conflict"] = (2, 3), ["--search"] = (0, 0), ["--build-index"] = (1, 1),
            ["--impact"] = (1, 1), ["--check-commit"] = (0, 2), ["--check-merge"] = (1, 1),
            ["--merge-driver"] = (3, 4), ["--install-merge-driver"] = (0, 0),
            ["--uninstall-merge-driver"] = (0, 0), ["--validate"] = (0, 0),
            ["--activity-batch"] = (0, 2), ["--write-map"] = (1, int.MaxValue),
            ["--write-jam-map"] = (0, 2), ["--write-cloud-maps"] = (0, 2),
            ["--write-ocean-map"] = (0, 2), ["--write-gossip"] = (0, 1),
            ["--write-traveltown"] = (0, 1), ["--write-mergecooking"] = (0, 1),
            ["--write-tasty"] = (0, 1), ["--write-activity"] = (1, 1),
            ["--all"] = (0, 0), ["--bugs"] = (0, 0), ["--review"] = (0, 0), ["--item"] = (1, 1),
        };
        if (args.Contains("--help") || args.Contains("-h"))
        {
            Console.WriteLine("NumDesTools.Scanner — usage: Scanner <command> [arguments]");
            Console.WriteLine(string.Join(Environment.NewLine, commands.Keys));
            Console.WriteLine("CLI authorization never prompts by default; --interactive explicitly permits a password dialog.");
            Console.WriteLine("--non-interactive forbids UI. --conflict-gui / --conflict-manager explicitly request GUI.");
            Console.WriteLine("Exit codes: 0 success/help, 2 invalid arguments, 3 authorization denied.");
            return 0;
        }
        var options = new Dictionary<string, (int Min, int Max)>(StringComparer.Ordinal)
        {
            ["--interactive"] = (0, 0), ["--non-interactive"] = (0, 0),
            ["--quiet"] = (0, 0), ["--no-add"] = (0, 0), ["--no-ai"] = (0, 0),
            ["--merged"] = (1, 1), ["--git-root"] = (1, 1), ["--root"] = (1, 1),
            ["--index"] = (1, 1), ["--max"] = (1, 1), ["--max-history"] = (1, 1),
            ["--file"] = (1, 1), ["--purge-config"] = (0, 0), ["--errors-only"] = (0, 0),
            ["--activity"] = (1, 1), ["--md"] = (0, 1), ["--pick"] = (0, 0),
            ["--release"] = (0, 0), ["--confirm"] = (0, 0), ["--force"] = (0, 0), ["--xlsx"] = (1, 1),
        };
        var parsed = new Dictionary<string, string[]>(StringComparer.Ordinal);
        for (var i = 0; i < args.Length;)
        {
            var name = args[i++];
            if (!commands.TryGetValue(name, out var arity) && !options.TryGetValue(name, out arity))
                return Invalid($"Unknown argument: {name}");
            var start = i;
            while (i < args.Length && !args[i].StartsWith('-')) i++;
            var values = args[start..i];
            if (values.Length < arity.Min || values.Length > arity.Max || values.Any(string.IsNullOrWhiteSpace))
                return Invalid($"Invalid/missing value for {name}");
            if (!parsed.TryAdd(name, values)) return Invalid($"Duplicate argument: {name}");
        }
        string Group(string name) => name is "--all" or "--bugs" or "--review" or "--item" ? "scan" : name;
        var modes = parsed.Keys.Where(commands.ContainsKey).Select(Group).Distinct().ToArray();
        if (modes.Length != 1) return Invalid("Specify exactly one command (see --help).");
        var mode = modes[0];
        if (mode is "--version" or "--merge-driver-status")
        {
            // Meta flags cannot be mixed into a mutating command to bypass authorization.
            if (args.Length != 1) return Invalid("Meta commands must be used alone.");
            if (mode == "--merge-driver-status") return null;
            var version = typeof(Program).Assembly.GetName().Version;
            Console.WriteLine($"NumDesTools.Scanner v{version?.ToString(3)}（xlsx merge driver / 冲突GUI / 影响面分析）");
            return 0;
        }
        var allowedOptions = mode switch
        {
            "--conflict-gui" => new[] { "--merged", "--no-add" },
            "--conflict" => ["--no-add"],
            "--auto-resolve" => ["--quiet"],
            "--conflict-manager" or "--conflict-manager-tui" or "--conflict-semantic-noop" => ["--git-root"],
            "--search" => ["--index"], "--impact" => ["--root"],
            "--check-commit" => ["--max", "--file", "--no-ai"],
            "--check-merge" => ["--max-history", "--file"],
            "--uninstall-merge-driver" => ["--purge-config"],
            "--validate" => ["--activity", "--md", "--errors-only", "--pick"],
            "scan" => ["--release", "--confirm", "--force", "--xlsx"],
            _ => Array.Empty<string>(),
        };
        foreach (var option in parsed.Keys.Where(options.ContainsKey))
        {
            if (option is not ("--interactive" or "--non-interactive") && !allowedOptions.Contains(option))
                return Invalid($"{option} is not valid for {mode}.");
            if (option is "--max" or "--max-history" &&
                (!int.TryParse(parsed[option][0], out var count) || count < 1))
                return Invalid($"{option} requires a positive integer.");
        }
        if (mode == "--export-lua")
        {
            var values = parsed[mode];
            var exportMode = values.FirstOrDefault()?.ToLowerInvariant() ?? "changed";
            if (exportMode is not ("changed" or "history" or "commit" or "paths" or "all"))
                return Invalid("Unknown export mode.");
            if ((exportMode is "commit" or "paths") && values.Length != 2)
                return Invalid($"{exportMode} requires a value.");
            if ((exportMode is "changed" or "all") && values.Length > 1)
                return Invalid($"Unexpected value for {exportMode}.");
            if (exportMode == "history" && values.Length == 2 &&
                (!int.TryParse(values[1], out var count) || count < 1))
                return Invalid("history requires a positive integer.");
        }
        if (mode == "--write-map" && parsed[mode].Skip(1).Any(v => !int.TryParse(v, out var n) || n < 1 || n > 10))
            return Invalid("Map numbers must be integers from 1 to 10.");
        var nonInteractive = parsed.ContainsKey("--non-interactive");
        if (nonInteractive && parsed.ContainsKey("--interactive"))
            return Invalid("--interactive and --non-interactive are mutually exclusive.");
        var gui = mode is "--conflict-gui" or "--conflict-manager";
        var tui = mode is "--conflict" or "--conflict-manager-tui" or "--search" || parsed.ContainsKey("--pick");
        if ((gui && nonInteractive) || (tui && (nonInteractive || !interactiveConsole)))
            return Invalid("This command requires interactive UI; omit --non-interactive and use a console for TUI commands.");
        var allowInteractive = !nonInteractive && (gui || (interactiveConsole && (tui || parsed.ContainsKey("--interactive"))));
        if (!allowInteractive && parsed.ContainsKey("--release") && !parsed.ContainsKey("--confirm"))
            return Invalid("Non-interactive --release requires explicit --confirm.");
        commandArgs = args.Where(a => a is not ("--interactive" or "--non-interactive")).ToArray();
        if (mode == "--auto-resolve" && !allowInteractive && !parsed.ContainsKey("--quiet"))
            commandArgs = [.. commandArgs, "--quiet"];
        return authorize(allowInteractive) ? null : 3;

        static int Invalid(string message)
        {
            Console.Error.WriteLine($"[args] {message} Use --help for usage.");
            return 2;
        }
    }

    [STAThread]
    static Task<int> Main(string[] args) =>
        Dispatch(args, Environment.UserInteractive && !Console.IsInputRedirected, GitUserAuth.EnsureAuthorized);

    // Production and tests share the full argument/auth gate and command dispatch.
    internal static async Task<int> Dispatch(string[] args, bool interactiveConsole, Func<bool, bool> authorize)
    {
        Console.OutputEncoding = Encoding.UTF8;
        var earlyExit = PrepareInvocation(args, interactiveConsole, authorize, out var commandArgs);
        if (earlyExit.HasValue)
            return earlyExit.Value;
        args = commandArgs;
        ExcelPackage.License.SetNonCommercialPersonal("NumDesTools");

        if (args.Contains("--conflict-gui"))
            return ConflictGui.Run(args);

        if (args.Contains("--auto-resolve"))
            return AutoResolve.Run(args);

        if (args.Contains("--export-lua"))
        {
            var idx = Array.IndexOf(args, "--export-lua");
            try
            {
                var repo = SvnGitTools.FindGitRoot(Environment.CurrentDirectory)
                    ?? throw new InvalidOperationException("当前目录不在 Git 仓库内。");
                var unityRoot = FindUnityRoot(repo)
                    ?? throw new InvalidOperationException("找不到关联 Unity 项目根（需要 Assets 和 ProjectSettings）。");
                var mode = idx + 1 < args.Length && !args[idx + 1].StartsWith("--", StringComparison.Ordinal)
                    ? args[idx + 1].ToLowerInvariant()
                    : "changed";
                string[] files;
                switch (mode)
                {
                    case "changed":
                        files = SvnGitTools.GitDiffAndStagedFiles(repo).ToArray();
                        break;
                    case "history":
                    {
                        var countText = idx + 2 < args.Length && !args[idx + 2].StartsWith("--", StringComparison.Ordinal)
                            ? args[idx + 2]
                            : "3";
                        if (!int.TryParse(countText, out var count) || count < 1)
                            throw new ArgumentException("history 次数必须是正整数。");
                        var author = SvnGitTools.GetGitUserInfo().Name;
                        if (string.IsNullOrWhiteSpace(author))
                            throw new InvalidOperationException("Git 未配置 user.name，无法按 NumDesTools 的“近期我的提交”模式筛选。");
                        files = SvnGitTools.GetRecentAuthorCommitFiles(repo, author, count).ToArray();
                        break;
                    }
                    case "commit":
                        files = SvnGitTools.GetCommitFiles(repo, RequireValue(args, idx + 2, "commit SHA")).ToArray();
                        break;
                    case "all":
                    {
                        var excelsRoot = FindExcelsRoot(repo)
                            ?? throw new InvalidOperationException("找不到 Excels 根目录（需要 Localizations/Tables/UIs）。");
                        files = FullExportScanner.ScanAllExcels(excelsRoot).ToArray();
                        break;
                    }
                    case "paths":
                        files = ReadExportPathList(RequireValue(args, idx + 2, "文件清单")).ToArray();
                        break;
                    default:
                        throw new ArgumentException("导出模式只能是 changed、history、commit、paths 或 all。");
                }
                files = files.Where(IsExportableExcel).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
                if (files.Length == 0)
                {
                    Console.WriteLine("[OK] 没有需要导出的 Excel 文件。");
                    return 0;
                }
                for (var fileIndex = 0; fileIndex < files.Length; fileIndex++)
                {
                    Console.WriteLine($"[CLI] 正在导出表 {fileIndex + 1}/{files.Length}: {files[fileIndex]}");
                    try
                    {
                        RunOnSta(() => ExcelExporter.ExportAllFromCli(new[] { files[fileIndex] }, unityRoot));
                        Console.WriteLine($"[CLI] 表导出完成: {files[fileIndex]}");
                    }
                    catch (Exception fileError)
                    {
                        Console.Error.WriteLine($"[CLI] 导表失败，文件 {files[fileIndex]}:");
                        Console.Error.WriteLine(FormatException(fileError));
                        throw;
                    }
                }
                Console.WriteLine($"[OK] 已按 NumDesTools 导表逻辑处理 {files.Length} 个 Excel 文件（模式：{mode}）。");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"[ERROR] 导表失败：{FormatException(ex)}");
                return 1;
            }
        }

        if (args.Contains("--conflict-manager"))
            return ConflictManager.Run(args);

        static string RequireValue(string[] args, int index, string label)
            => index < args.Length && !args[index].StartsWith("--", StringComparison.Ordinal)
                ? args[index]
                : throw new ArgumentException($"缺少 {label}。");

        static string FormatException(Exception exception)
        {
            var builder = new StringBuilder();
            var current = exception;
            var level = 0;
            while (current is not null)
            {
                builder.AppendLine($"[{level}] {current.GetType().FullName}: {current.Message}");
                if (!string.IsNullOrWhiteSpace(current.StackTrace))
                    builder.AppendLine(current.StackTrace);
                current = current.InnerException;
                level++;
                if (level > 12)
                    break;
                if (current is not null)
                    builder.AppendLine("--- InnerException ---");
            }
            return builder.ToString().TrimEnd();
        }

        static void RunOnSta(Action action)
        {
            Exception? captured = null;
            var thread = new Thread(() =>
            {
                try
                {
                    action();
                }
                catch (Exception exception)
                {
                    captured = exception;
                }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            if (captured is not null)
                ExceptionDispatchInfo.Capture(captured).Throw();
        }


        static IEnumerable<string> ReadExportPathList(string path)
        {
            if (!File.Exists(path))
                throw new FileNotFoundException("导出文件清单不存在。", path);
            return File.ReadAllLines(path, Encoding.UTF8)
                .Select(p => p.Trim())
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Select(p => Path.GetFullPath(p));
        }

        static string? FindUnityRoot(string repo)
        {
            var candidates = Directory.EnumerateDirectories(repo, "*", SearchOption.TopDirectoryOnly)
                .Append(repo);
            var parent = Directory.GetParent(repo)?.FullName;
            if (parent is not null)
                candidates = candidates.Concat(Directory.EnumerateDirectories(parent, "*", SearchOption.TopDirectoryOnly));
            return candidates.FirstOrDefault(d =>
                Directory.Exists(Path.Combine(d, "Assets"))
                && Directory.Exists(Path.Combine(d, "ProjectSettings"))
            );
        }

        static string? FindExcelsRoot(string repo)
        {
            var candidates = new[]
            {
                Path.Combine(repo, "Excels"),
                Path.Combine(repo, "public", "Excels"),
                Path.Combine(repo, "Public", "Excels"),
            };
            return candidates.FirstOrDefault(d => Directory.Exists(d) &&
                new[] { "Localizations", "Tables", "UIs" }.Any(s => Directory.Exists(Path.Combine(d, s))));
        }

        static bool IsExportableExcel(string path)
        {
            var name = Path.GetFileName(path);
            return (name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) || name.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
                && !name.Contains('#') && !name.Contains('~') && !name.EndsWith(".xlsm", StringComparison.OrdinalIgnoreCase);
        }


        if (args.Contains("--conflict-manager-tui"))
            return ConflictManagerTui.Run(args);

        if (args.Contains("--conflict-semantic-noop"))
            return ConflictSemanticNoOp.Run(args);

        if (args.Contains("--conflict"))
            return ConflictTui.Run(args);

        if (args.Contains("--search"))
            return SearchTui.Run(args);

        if (args.Contains("--build-index"))
            return IndexBuilder.Run(args);

        if (args.Contains("--impact"))
            return ImpactAnalyzer.Run(args);

        if (args.Contains("--check-commit"))
            return CommitCheckRunner.Run(args, TypeSafeConfig.ApiKey, TypeSafeConfig.Endpoint);

        if (args.Contains("--check-merge"))
            return MergeAuditRunner.Run(args);

        if (args.Contains("--merge-driver"))
            return XlsxMergeDriver.Run(args);

        if (args.Contains("--install-merge-driver")
            || args.Contains("--uninstall-merge-driver")
            || args.Contains("--merge-driver-status"))
            return MergeDriverInstaller.Run(args);

        if (args.Contains("--validate"))
            return ConfigValidator.Run(args);

        if (args.Contains("--activity-batch"))
        {
            int idx = Array.IndexOf(args, "--activity-batch");
            var idsFile =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--")
                    ? args[idx + 1]
                    : @"C:\Users\cent\Documents\tmp\activity_ids_since_2026_03_01.txt";
            var mdPath =
                idx + 2 < args.Length && !args[idx + 2].StartsWith("--") ? args[idx + 2] : null;

            if (!File.Exists(idsFile))
            {
                Console.Error.WriteLine($"[ERROR] 活动 ID 清单文件不存在：{idsFile}");
                return 1;
            }

            var allIds = File.ReadAllLines(idsFile, Encoding.UTF8)
                .Select(s => s.Trim())
                .Where(s => !string.IsNullOrEmpty(s) && s.All(char.IsDigit))
                .ToHashSet();

            Console.WriteLine($"读取到 {allIds.Count} 个活动 ID，开始批量验证...");

            var excelPath = @"C:\M1Work\public\Excels\Tables\ActivityClientData.xlsx";
            var result = ActivityConfigValidator.RunHeadless(excelPath, allIds);

            Console.WriteLine();
            Console.WriteLine(
                result.Success
                    ? $"✅ 批量验证完成：{result.ErrorCount} 个配置问题"
                    : $"❌ 批量验证失败：{result.ErrorMessage}"
            );
            Console.WriteLine(
                $"详细报告：{Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)}\\tmp\\activity_batch_result.txt"
            );

            if (mdPath != null && result.ReportText is { Length: > 0 })
            {
                Directory.CreateDirectory(Path.GetDirectoryName(mdPath)!);
                File.WriteAllText(mdPath, result.ReportText, Encoding.UTF8);
                Console.WriteLine($"📄 Markdown 报告：{mdPath}");
            }

            return result.Success ? 0 : 1;
        }

        if (args.Contains("--write-map"))
        {
            int idx = Array.IndexOf(args, "--write-map");
            if (idx < 0 || idx + 1 >= args.Length)
            {
                Console.WriteLine("[ERROR] 用法：--write-map <lte_template.xlsx> [图号...]");
                return 1;
            }
            var xlsxPath = args[idx + 1];
            var mapNums = args.Skip(idx + 2)
                .Select(s => int.TryParse(s, out var n) ? n : -1)
                .Where(n => n >= 1 && n <= 10)
                .ToList();
            if (mapNums.Count == 0)
                LteMapWriter.RunAll(xlsxPath);
            else
                foreach (var n in mapNums)
                    LteMapWriter.Run(xlsxPath, n);
            return 0;
        }

        if (args.Contains("--write-jam-map"))
        {
            int idx = Array.IndexOf(args, "--write-jam-map");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            var dataPath =
                idx + 2 < args.Length && !args[idx + 2].StartsWith("--") ? args[idx + 2] : null;
            if (dataPath != null)
                JamMapWriter.Run(outDir, dataPath);
            else
                JamMapWriter.Run(outDir);
            return 0;
        }

        if (args.Contains("--write-gossip"))
        {
            int idx = Array.IndexOf(args, "--write-gossip");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            GossipHarborWriter.Run(outDir);
            return 0;
        }

        if (args.Contains("--write-traveltown"))
        {
            int idx = Array.IndexOf(args, "--write-traveltown");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            TravelTownWriter.Run(outDir);
            return 0;
        }

        if (args.Contains("--write-mergecooking"))
        {
            int idx = Array.IndexOf(args, "--write-mergecooking");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            MergeCookingWriter.Run(outDir);
            return 0;
        }

        if (args.Contains("--write-tasty"))
        {
            int idx = Array.IndexOf(args, "--write-tasty");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            TastyTravelsWriter.Run(outDir);
            return 0;
        }

        if (args.Contains("--write-cloud-maps"))
        {
            int idx = Array.IndexOf(args, "--write-cloud-maps");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            var dataDir =
                idx + 2 < args.Length && !args[idx + 2].StartsWith("--") ? args[idx + 2] : null;
            CloudMapWriter.RunAll(outDir, dataDir);
            return 0;
        }
        if (args.Contains("--write-ocean-map"))
        {
            int idx = Array.IndexOf(args, "--write-ocean-map");
            var outDir =
                idx + 1 < args.Length && !args[idx + 1].StartsWith("--") ? args[idx + 1] : null;
            var dataDir =
                idx + 2 < args.Length && !args[idx + 2].StartsWith("--") ? args[idx + 2] : null;
            CloudMapWriter.Run(CloudMapWriter.KnownActivities[0], outDir, dataDir);
            return 0;
        }

        if (args.Contains("--write-activity"))
        {
            int idx = Array.IndexOf(args, "--write-activity");
            if (idx < 0 || idx + 1 >= args.Length)
            {
                Console.WriteLine("[ERROR] 用法：--write-activity <write_plan.json>");
                return 1;
            }
            return ActivityWriter.RunFromFile(args[idx + 1]).IsSuccess ? 0 : 1;
        }

        bool releaseMode = args.Contains("--release");
        bool confirmMode = args.Contains("--confirm");
        bool fetchAll = args.Contains("--all");
        bool bugsMode = args.Contains("--bugs");
        bool reviewOnly = args.Contains("--review");
        bool forceMode = args.Contains("--force");
        var xlsxIdx = Array.IndexOf(args, "--xlsx");
        var summaryXlsx = xlsxIdx >= 0 && xlsxIdx + 1 < args.Length ? args[xlsxIdx + 1] : null;
        var summaryApiKey = Environment.GetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN") ?? "";
        var summaryBaseUrl = "https://litellm.solotopia.net/v1";
        List<string>? itemIds = null;
        int itemIdx = Array.IndexOf(args, "--item");
        if (itemIdx >= 0 && itemIdx + 1 < args.Length)
            itemIds = args[itemIdx + 1]
                .Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                .ToList();

        (FeishuMcpClient.McpToken, FeishuMcpClient.ProjectKey) = Helpers.LoadFeishuConfig();

        var rules = Helpers.LoadRules();
        var typeIndex = new ActivityTypeIndex();
        typeIndex.Load(Helpers.ActivityXlsx);

        var reviewer = new KnowledgeReviewer(Helpers.ConfigDir);

        if (reviewOnly)
        {
            await reviewer.RunReviewPassAsync(rules, typeIndex);
            return 0;
        }

        ScanOrchestrator.WarnIfConfigDirty(rules);

        var writtenItems = Helpers.LoadSet(Helpers.WrittenItemsPath);
        var noPermItems = Helpers.LoadSet(Helpers.NoPermItemsPath);

        if (bugsMode)
        {
            Console.WriteLine(
                $"\n[{Helpers.Now()}] {(itemIds != null ? $"缺陷分析 指定ID {string.Join(",", itemIds)}" : "缺陷全量分析")}..."
            );
            var kb = reviewer.LoadKnowledge();
            var pending = await ScanOrchestrator.ScanIssuesAsync(
                rules,
                typeIndex,
                reviewer,
                kb,
                itemIds,
                fetchAll: true,
                force: forceMode,
                writtenItems: writtenItems,
                noPermItems: noPermItems
            );
            if (pending.Count == 0)
            {
                Console.WriteLine("[INFO] 无待分析缺陷。");
                return 0;
            }

            var docPath = ReportGenerator.WriteBugDoc(pending);
            if (summaryXlsx is not null)
                await ReportGenerator.GenerateSummaryAsync(
                    summaryXlsx,
                    summaryApiKey,
                    summaryBaseUrl,
                    TypeSafeConfig.ApiKey,
                    TypeSafeConfig.Endpoint
                );
            Console.WriteLine($"\n[INFO] 缺陷分析文档：{docPath}");

            if (!releaseMode)
            {
                Console.WriteLine("[INFO] 测试模式，以上为分析结果，不执行写入。");
                Console.WriteLine("[INFO] 使用 --release 参数启动可开启写入飞书缺陷评论。");
                return 0;
            }
            return await ScanOrchestrator.WriteToFeishu(pending, confirmMode, "[缺陷评论]") ? 0 : 1;
        }

        if (itemIds != null || fetchAll)
        {
            var label = itemIds != null ? $"指定ID {string.Join(",", itemIds)}" : "全量扫描";
            Console.WriteLine($"\n[{Helpers.Now()}] {label}...");
            var kb = reviewer.LoadKnowledge();
            var seen = new HashSet<string>();
            var pending = await ScanOrchestrator.ScanStoriesAsync(
                rules,
                typeIndex,
                reviewer,
                kb,
                seen,
                itemIds,
                fetchAll,
                forceMode,
                writtenItems,
                noPermItems
            );
            if (pending.Count > 0)
            {
                var writeSucceeded = await ScanOrchestrator.PromptAndWrite(pending, releaseMode, confirmMode);
                if (summaryXlsx is not null)
                    await ReportGenerator.GenerateSummaryAsync(
                        summaryXlsx,
                        summaryApiKey,
                        summaryBaseUrl,
                        TypeSafeConfig.ApiKey,
                        TypeSafeConfig.Endpoint
                    );
                if (!writeSucceeded)
                    return 1;
            }
            else
                Console.WriteLine("[INFO] 无待写入项。");
            return 0;
        }

        Console.WriteLine("[INFO] 请指定模式：--all | --bugs | --review | --item <id>");
        return 1;
    }
}
