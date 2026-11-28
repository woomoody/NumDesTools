using System.Net;
using System.Net.Http;
using System.Text;
using Newtonsoft.Json;

// This file belongs only to ScannerExitIsolation. No production bypass is installed.
namespace OfficeOpenXml { internal sealed class UnusedNamespaceMarker { } }
namespace NumDesTools.Config { internal static class TypeSafeConfig { internal static string ApiKey => ""; internal static string Endpoint => ""; } }
namespace NumDesTools.Scanner
{
    // Only satisfies typeof(Program) in the unexercised --version gate.
    internal sealed class Program { }
    internal static class Harness
    {
        internal static string Root = "";
        internal static int Port;
        internal static string Scenario = "";
        internal static FileStream? HeldLock;
        internal static readonly string ScratchBase = @"C:\Users\cent\AppData\Local\hermes\cache\scratch\scanner-isolation\runs";

        private static async Task<int> Main(string[] args)
        {
            if (args.Length != 3 || !int.TryParse(args[1], out Port) || Port is < 1 or > 65535 ||
                args[0] is not ("ok" or "locked" or "denied" or "pre-corrupt" or "remote-fail" or "mixed" or "bug-ok" or "bug-remote-fail" or "endpoint-denied" or "preview" or "cancel" or "bug-preview" or "bug-cancel" or "skip-permission" or "skip-permission-removed" or "bug-skip-permission" or "bug-skip-mixed" or "bug-keyword-noperm-late" or "direct-unknown-skip" or "noperm-late" or "permission-fail" or "summary-success-fail" or "summary-remote-fail" or "bug-summary-fail"))
                return 64;
            Scenario = args[0];
            ScannerStateTransaction.TestHook = null; // No transaction faults are injected by this driver.
            var parent = Path.GetFullPath(ScratchBase).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            Root = Path.GetFullPath(args[2]);
            if (!Root.StartsWith(parent, StringComparison.OrdinalIgnoreCase) || !Directory.Exists(Root)) return 65;
            if ((File.GetAttributes(Root) & FileAttributes.ReparsePoint) != 0) return 65;
            Environment.CurrentDirectory = Root;
            if (Scenario == "endpoint-denied")
            {
                try { FeishuMcpClient.ValidateEndpoint(new UriBuilder("http", "192.0.2.1").Uri); }
                catch (InvalidOperationException) { Console.WriteLine("Non-loopback rejected before request."); return 0; }
                return 1;
            }
            string[] command = Scenario switch
            {
                "preview" => ["--item", "123", "--force", "--non-interactive"],
                "cancel" => ["--item", "123", "--release", "--force", "--interactive"],
                "bug-preview" => ["--bugs", "--force", "--non-interactive"],
                "bug-cancel" => ["--bugs", "--release", "--force", "--interactive"],
                _ when Scenario.StartsWith("bug-", StringComparison.Ordinal) => ["--bugs", "--release", "--confirm", "--force", "--non-interactive"],
                _ => ["--item", "123", "--release", "--confirm", "--force", "--non-interactive"],
            };
            if (Scenario.Contains("summary-", StringComparison.Ordinal))
                command = [.. command, "--xlsx", Path.Combine(Root, "summary.synthetic")];
            if (Scenario is "cancel" or "bug-cancel") Console.SetIn(new StringReader("n\n"));
            try
            {
                if (Scenario == "direct-unknown-skip")
                    return await ScanOrchestrator.WriteToFeishu(
                        [new PendingItem { Id = "123", Name = "fixture", SkipComment = true, SkipReason = "other synthetic reason" }],
                        true, "fixture", Helpers.NoPermItemsPath, Helpers.WrittenItemsPath) ? 0 : 1;
                return await ExtractedDispatch.Run(command, _ => Scenario != "denied");
            }
            catch (Exception ex)
            {
                // Unlike production's unhandled Main exception, the test driver explicitly maps
                // an exception to 1 so the host never opens a crash dialog.
                Console.Error.WriteLine("[test-entry exception] " + ex);
                return 1;
            }
            finally { HeldLock?.Dispose(); }
        }
    }

    internal static partial class Helpers
    {
        internal static string ConfigDir => Harness.Root;
        internal static string ActivityXlsx => Path.Combine(Harness.Root, "absent-fixture.xlsx");
        internal static string TablesDir => Harness.Root;
        internal static string WrittenItemsPath => Path.Combine(Harness.Root, "written_items.json");
        internal static string NoPermItemsPath => Path.Combine(Harness.Root, "no_permission_items.json");
        internal const int ConfirmTimeoutSec = 1;
        internal static (string, string) LoadFeishuConfig() => ("synthetic", "fixture");
        internal static ActivityTableRules LoadRules() => new() { TypeTableMap = new() { ["2"] = "Synthetic" } };
        internal static bool IsPermissionError(Exception ex) => ex.Message.Contains("1000052092") || ex.Message.Contains("无权编辑");
        internal static string Truncate(string s, int max) => s.Length <= max ? s : s[..max] + "…";
        internal static string Now() => DateTime.Now.ToString("HH:mm:ss");
    }

    internal static class FeishuMcpClient
    {
        internal static string McpToken = "";
        internal static string ProjectKey = "";
        internal const string StoryContentFieldKey = "fixture-story";
        internal const string IssueDescFieldKey = "fixture-issue";
        private static readonly HttpClient Client = new(new HttpClientHandler { UseProxy = false });
        private static Uri Endpoint()
        {
            var uri = new Uri($"http://127.0.0.1:{Harness.Port}/");
            ValidateEndpoint(uri);
            return uri;
        }
        internal static void ValidateEndpoint(Uri uri)
        {
            if (uri.Scheme != "http" || uri.Host != "127.0.0.1" || !IPAddress.TryParse(uri.Host, out var ip) || !ip.Equals(IPAddress.Loopback))
                throw new InvalidOperationException("Non-loopback address forbidden.");
        }
        private static async Task Send(string operation, string item)
        {
            using var req = new HttpRequestMessage(HttpMethod.Post, Endpoint());
            req.Content = new StringContent(JsonConvert.SerializeObject(new { operation, item }), Encoding.UTF8, "application/json");
            using var result = await Client.SendAsync(req);
            if (Harness.Scenario == "permission-fail" && operation == "update")
                throw new InvalidOperationException("无权编辑 (synthetic)");
            result.EnsureSuccessStatusCode();
        }
        internal static async Task<string> GetCurrentFieldValueAsync(string item, string field) { await Send("get", item); return ""; }
        internal static async Task UpdateTextField(string item, string type, string field, string text)
        {
            await Send("update", item);
            if (Harness.Scenario == "locked")
                Harness.HeldLock = new FileStream(Helpers.WrittenItemsPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None);
        }
    }

    // Synthetic fetch boundary; no live service or user records.
    internal static class FeishuWorkItemFetcher
    {
        internal static Task<List<WorkItem>> FetchStoriesAsync(List<string>? itemIds = null, bool fetchAll = false) =>
            Task.FromResult(Harness.Scenario == "mixed"
                ? new List<WorkItem> { new("123", "活动 fixture", "type=2", "open"), new("124", "活动 fixture", "type=2", "open") }
                : new List<WorkItem> { new("123", "活动 fixture", "type=2", "open") });
        internal static Task<List<WorkItem>> FetchIssuesAsync(List<string>? itemIds = null, bool fetchAll = false) =>
            Task.FromResult(Harness.Scenario == "bug-skip-mixed"
                ? new List<WorkItem> { new("123", "奖励 123456", "", "open"), new("124", "散步 123456", "", "open"), new("125", "奖励 123456", "", "open"), new("126", "奖励 123456", "", "open") }
                : Harness.Scenario == "bug-keyword-noperm-late"
                ? new List<WorkItem> { new("123", "散步 123456", "", "open") }
                : new List<WorkItem> { new("123", "奖励 123456", "", "open") });
        internal static Task<bool> HasExistingAiCommentAsync(WorkItem item, string marker) => throw new InvalidOperationException("Unexpected comment lookup");
        internal static Task<List<(string CommentId, string Content)>> GetCommentsAsync(string id)
        {
            if (Harness.Scenario is "noperm-late" or "bug-keyword-noperm-late") File.WriteAllText(Helpers.NoPermItemsPath, "{\"123\":\"fixture\"}");
            if (Harness.Scenario == "skip-permission-removed") File.Delete(Helpers.NoPermItemsPath);
            return Task.FromResult(new List<(string, string)>());
        }
        internal static bool HasExistingAiDescription(WorkItem item, string marker) => throw new InvalidOperationException("Review disabled");
        internal static List<string> ExtractActivityIds(string value) => value.Contains("123456") ? ["123456"] : [];
    }
    public sealed class ActivityTypeIndex
    {
        public IReadOnlyList<(string Note, int Type)> TypeIndex => Array.Empty<(string, int)>();
        public void Load(string path) { if (path != Helpers.ActivityXlsx || File.Exists(path)) throw new InvalidOperationException("Workbook access forbidden"); }
        public (int?, string) LookupByActivityId(string id) => id == "123456" ? (2, "synthetic") : throw new InvalidOperationException("Workbook access forbidden");
    }
    internal static class GitCommitAnalyzer { internal static string? Analyze(string a, string b, List<string> c) => null; }
    internal sealed class FindChainAnalyzer { internal string? Analyze(string a, string b) => a is "奖励 123456" or "散步 123456" ? null : throw new InvalidOperationException("Workbook access forbidden"); }
    internal static class L1_TableValidator { internal static TableValidationReport Validate(string a, TableDef b) => throw new InvalidOperationException("Workbook access forbidden"); }
    internal static class L2_RefValidator { internal static TableValidationReport Validate(string a, TableDef b, ActivityTableRules c) => throw new InvalidOperationException("Workbook access forbidden"); }
    internal static class ReportGenerator
    {
        internal static Task GenerateSummaryAsync(string path, string apiKey, string baseUrl, string? typeSafeApiKey = null, string? typeSafeEndpoint = null)
        {
            if (Path.GetDirectoryName(Path.GetFullPath(path)) != Harness.Root) throw new InvalidOperationException("Non-scratch summary forbidden");
            throw new IOException("synthetic summary failure");
        }
        internal static string WriteBugDoc(List<PendingItem> items)
        {
            var path = Path.Combine(Harness.Root, "bug-fixture.md");
            File.WriteAllText(path, "synthetic bug review");
            return path;
        }
        internal static void WriteReviewDoc(List<PendingItem> items, string path)
        {
            if (Path.GetDirectoryName(Path.GetFullPath(path)) != Harness.Root) throw new InvalidOperationException("Non-scratch path forbidden");
            File.WriteAllText(path, "synthetic review");
        }
    }
}
