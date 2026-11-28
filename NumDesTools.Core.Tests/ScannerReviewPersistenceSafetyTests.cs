using System.Net;
using System.Net.Sockets;
using System.Text;
using NumDesTools.Scanner;

namespace NumDesTools.Core.Tests;

[CollectionDefinition("Scanner review persistence", DisableParallelization = true)]
public sealed class ScannerReviewPersistenceCollection { }

[Collection("Scanner review persistence")]
public sealed class ScannerReviewPersistenceSafetyTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "scanner-review-safety-" + Guid.NewGuid().ToString("N"));
    private readonly string _oldUrl = FeishuMcpClient.McpUrl;

    public ScannerReviewPersistenceSafetyTests() => Directory.CreateDirectory(_root);

    [Theory]
    [InlineData("knowledge_base.json")]
    [InlineData("reviewed_state.json")]
    public async Task CorruptState_ReviewRefusesAndPreservesBothFiles(string corrupt)
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{\"item\":[\"comment\"]}");
        File.WriteAllText(Path.Combine(_root, corrupt), "{BROKEN");
        var beforeKnowledge = File.ReadAllBytes(knowledge);
        var beforeReviewed = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer();
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()));
        Assert.True(error != null && beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge)) && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"Review must reject corrupt {corrupt} without writing either file; error={error?.GetType().Name ?? "none"}, knowledgeUnchanged={beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge))}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    [Fact]
    public async Task MalformedKnowledgeEntryCollection_DoesNotDiscardExistingData()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":{\"legacy\":\"must not lose\"}}");
        File.WriteAllText(reviewed, "{\"item\":[\"comment\"]}");
        var beforeKnowledge = File.ReadAllBytes(knowledge);
        var beforeReviewed = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()));
        Assert.True(error != null && beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge)) && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"Invalid collection must not be replaced; error={error?.GetType().Name ?? "none"}, knowledgeUnchanged={beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge))}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    [Fact]
    public async Task InvalidReviewState_ErrorNamesAffectedFile()
    {
        var path = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(path, "{BROKEN");
        var error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()));
        Assert.NotNull(error);
        Assert.Contains(path, error.ToString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WrittenItems_CorruptStateMustNotBeOverwritten()
    {
        var path = Path.Combine(_root, "written_items.json");
        File.WriteAllText(path, "{BROKEN");
        var before = File.ReadAllBytes(path);
        var error = Record.Exception(() => Helpers.SaveSet(path, "new-item"));
        Assert.True(error != null && before.SequenceEqual(File.ReadAllBytes(path)),
            $"SaveSet must reject corrupt input and preserve bytes; error={error?.GetType().Name ?? "none"}, unchanged={before.SequenceEqual(File.ReadAllBytes(path))}");
    }

    [Fact]
    public async Task RemoteSucceeded_LocalProgressLocked_MustNotReturnSuccess()
    {
        var path = Path.Combine(_root, "written_items.json");
        var noPerm = Path.Combine(_root, "no_permission_items.json");
        File.WriteAllText(path, "{\"old\":\"2020-01-01\"}");
        var before = File.ReadAllBytes(path);
        using var server = new EmptyFeishuServer();
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var pending = new List<PendingItem> { new() { Id = "123", Name = "fixture", ItemType = "story", Comment = "synthetic" } };
        Exception? error;
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            error = await Record.ExceptionAsync(() => ScanOrchestrator.WriteToFeishu(pending, true, "test", noPerm, path));
        Assert.Equal(2, server.RequestCount); // Loopback GetCurrent + Update, not a real remote write.
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.True(error != null, "A local progress failure after a loopback-successful update must not return success.");
        Assert.Contains("partial", error!.ToString(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void WrittenItems_FailedRollbackRecoversBeforeNextRead()
    {
        var path = Path.Combine(_root, "written_items.json");
        File.WriteAllText(path, "{\"old\":\"2020-01-01\"}");
        var original = File.ReadAllBytes(path);
        ScannerStateTransaction.TestHook = stage => { if (stage is "written:0" or "rollback:0") throw new IOException("injected " + stage); };
        try { Assert.IsType<AggregateException>(Record.Exception(() => Helpers.SaveSet(path, "new"))); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.True(File.Exists(path + ".scanner.journal"));
        Assert.Equal(new[] { "old" }, Helpers.LoadSet(path).ToArray());
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.False(File.Exists(path + ".scanner.journal"));
        Helpers.SaveSet(path, "new");
        Assert.Equal(new[] { "new", "old" }, Helpers.LoadSet(path).Order().ToArray());
    }

    [Fact]
    public void WrittenItems_LockRefusesThenRetryPreservesExistingEntries()
    {
        var path = Path.Combine(_root, "written_items.json");
        File.WriteAllText(path, "{\"old\":\"2020-01-01\"}");
        var before = File.ReadAllBytes(path);
        Exception? error;
        using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            error = Record.Exception(() => Helpers.SaveSet(path, "new"));
        Assert.NotNull(error);
        Assert.Equal(before, File.ReadAllBytes(path));
        Helpers.SaveSet(path, "new");
        Assert.Equal(new[] { "new", "old" }, Helpers.LoadSet(path).Order().ToArray());
    }

    [Fact]
    public async Task ExternalReplacementAfterRead_IsNotOverwritten()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{\"item\":[\"comment\"]}");
        var beforeReviewed = File.ReadAllBytes(reviewed);
        const string external = "{\"type_77\":[]}";
        var replacement = Path.Combine(_root, "external.json");
        File.WriteAllText(replacement, external);
        using var server = new EmptyFeishuServer { IncludeNote = true, OnRequest = () => File.Move(replacement, knowledge, true) };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()));
        Assert.True(error != null && File.ReadAllText(knowledge) == external && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"A changed version must not be overwritten or partially committed; error={error?.GetType().Name ?? "none"}, externalPreserved={File.ReadAllText(knowledge) == external}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    [Fact]
    public async Task SameLengthAndTimestampExternalReplacement_IsNotOverwritten()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{\"item\":[\"comment\"]}");
        var timestamp = File.GetLastWriteTimeUtc(knowledge);
        var originalLength = new FileInfo(knowledge).Length;
        var beforeReviewed = File.ReadAllBytes(reviewed);
        var replacement = Path.Combine(_root, "replacement.json");
        File.WriteAllText(replacement, "{\"type_3\":[]}");
        File.SetLastWriteTimeUtc(replacement, timestamp);
        Assert.Equal(new FileInfo(knowledge).Length, new FileInfo(replacement).Length);
        Assert.Equal(timestamp, File.GetLastWriteTimeUtc(replacement));
        var sameMetadataAfterReplacement = false;
        using var server = new EmptyFeishuServer { IncludeNote = true, OnRequest = () =>
        {
            File.Move(replacement, knowledge, true);
            sameMetadataAfterReplacement = new FileInfo(knowledge).Length == originalLength && File.GetLastWriteTimeUtc(knowledge) == timestamp;
        } };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()));
        Assert.True(sameMetadataAfterReplacement, "Fixture did not preserve equal length and timestamp on the actual target.");
        Assert.True(error != null && File.ReadAllText(knowledge) == "{\"type_3\":[]}" && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"Equal metadata must not hide changed bytes; error={error?.GetType().Name ?? "none"}, externalPreserved={File.ReadAllText(knowledge) == "{\"type_3\":[]}"}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    [Fact]
    public async Task LateWriteFailure_ReportsKnowledgeWasAlreadyCommitted()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        var beforeKnowledge = File.ReadAllBytes(knowledge);
        FileStream? held = null;
        using var server = new EmptyFeishuServer { IncludeNote = true, OnRequest = () => held = new FileStream(reviewed, FileMode.Open, FileAccess.ReadWrite, FileShare.None) };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        Exception? error;
        try { error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new())); }
        finally { held?.Dispose(); }
        Assert.NotNull(error);
        if (!beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge)))
        {
            Assert.Contains("partial", error.ToString(), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("knowledge_base.json", error.ToString(), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("reviewed_state.json", error.ToString(), StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public async Task ReviewedFileReadOnly_WriteFailureMustNotCommitKnowledge()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        var beforeKnowledge = File.ReadAllBytes(knowledge);
        var beforeReviewed = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        File.SetAttributes(reviewed, File.GetAttributes(reviewed) | FileAttributes.ReadOnly);
        Exception? error;
        try { error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new())); }
        finally { File.SetAttributes(reviewed, File.GetAttributes(reviewed) & ~FileAttributes.ReadOnly); }
        Assert.True(error != null && beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge)) && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"A write-protected state must leave both originals intact; error={error?.GetType().Name ?? "none"}, knowledgeUnchanged={beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge))}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    [Fact]
    public async Task LockAfterRead_ReviewDoesNotPartiallyCommit()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{\"item\":[\"comment\"]}");
        var beforeKnowledge = File.ReadAllBytes(knowledge);
        var beforeReviewed = File.ReadAllBytes(reviewed);
        FileStream? held = null;
        using var server = new EmptyFeishuServer { IncludeNote = true, OnRequest = () => held = new FileStream(reviewed, FileMode.Open, FileAccess.ReadWrite, FileShare.None) };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        Exception? error;
        try { error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new())); }
        finally { held?.Dispose(); }
        Assert.True(error != null && beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge)) && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"A late lock must leave both originals intact; error={error?.GetType().Name ?? "none"}, knowledgeUnchanged={beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge))}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    [Fact]
    public void CorruptRecoveryJournal_BlocksReadWithoutChangingTargets()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        var journal = Path.Combine(_root, ".scanner-review.journal");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        File.WriteAllText(journal, "{BROKEN");
        var kb = File.ReadAllBytes(knowledge);
        var state = File.ReadAllBytes(reviewed);
        var recovery = File.ReadAllBytes(journal);
        Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge()));
        Assert.Equal(kb, File.ReadAllBytes(knowledge));
        Assert.Equal(state, File.ReadAllBytes(reviewed));
        Assert.Equal(recovery, File.ReadAllBytes(journal));
    }

    [Fact]
    public async Task InterruptedFirstCreation_RefusesAmbiguousFileAndKeepsJournal()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("injected creation/rollback interruption"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        File.WriteAllText(knowledge, "{\"external\":[]}");
        var original = File.ReadAllBytes(knowledge);
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge()));
        Assert.Equal(original, File.ReadAllBytes(knowledge));
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
    }

    [Fact]
    public async Task InterruptedFirstCreation_RecoversOwnedUnmodifiedFile()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("injected creation/rollback interruption"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        var reviewer = new KnowledgeReviewer(_root);
        var error = Record.Exception(() => reviewer.LoadKnowledge());
        Assert.True(error == null, $"An unchanged transaction-owned new file must recover automatically: {error}");
        Assert.False(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
    }

    [Fact]
    public async Task InterruptedPublication_KeepsIdentityAnchorUntilRecovery()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("injected interruption"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        var journal = Newtonsoft.Json.Linq.JObject.Parse(File.ReadAllText(Path.Combine(_root, ".scanner-review.journal")));
        var anchor = journal["Entries"]![0]!["StagePath"]!.ToString();
        Assert.True(File.Exists(anchor), "A live identity anchor is required after publication so deletion/recreation cannot recycle its file ID before recovery.");
    }

    [Fact]
    public async Task InterruptedCreation_DeletedAnchorRefusesRecoveryAndPreservesTarget()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("injected interruption"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        var journalPath = Path.Combine(_root, ".scanner-review.journal");
        var journal = Newtonsoft.Json.Linq.JObject.Parse(File.ReadAllText(journalPath));
        var anchor = journal["Entries"]![0]!["StagePath"]!.ToString();
        Assert.True(File.Exists(anchor), "The published state must have a retained identity anchor before its deletion can be tested.");
        var target = Path.Combine(_root, "knowledge_base.json");
        var originalTarget = File.ReadAllBytes(target);
        var originalJournal = File.ReadAllBytes(journalPath);
        File.Delete(anchor);
        Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge()));
        Assert.Equal(originalTarget, File.ReadAllBytes(target));
        Assert.Equal(originalJournal, File.ReadAllBytes(journalPath));
    }

    [Fact]
    public void FirstCreation_HardLinkNameCollisionFailsBeforeTargetAndCanRetry()
    {
        var target = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        var original = Encoding.UTF8.GetBytes("{\"prior\":[\"x\"]}");
        var external = Encoding.UTF8.GetBytes("foreign anchor bytes");
        File.WriteAllBytes(reviewed, original);
        string? occupiedAnchor = null;
        ScannerStateTransaction.TestHook = stage =>
        {
            if (stage != "anchor-create:0") return;
            var publish = Assert.Single(Directory.GetFiles(_root, "*.scanner-publish"));
            occupiedAnchor = publish[..^".scanner-publish".Length] + ".scanner-new";
            File.WriteAllBytes(occupiedAnchor, external);
        };
        try { Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).SaveKnowledge(new KnowledgeBase()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.NotNull(occupiedAnchor);
        Assert.False(File.Exists(target));
        Assert.Equal(original, File.ReadAllBytes(reviewed));
        Assert.Equal(external, File.ReadAllBytes(occupiedAnchor!));
        Assert.False(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        File.Delete(occupiedAnchor!); // test-owned collision fixture only
        new KnowledgeReviewer(_root).SaveKnowledge(new KnowledgeBase());
        Assert.True(File.Exists(target));
        Assert.Equal(original, File.ReadAllBytes(reviewed));
    }

    [Fact]
    public void Recovery_AnchorCleanupFailureKeepsJournalAndRetries()
    {
        var target = Path.Combine(_root, "knowledge_base.json");
        var journal = Path.Combine(_root, ".scanner-review.journal");
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("interrupt"); };
        try { Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).SaveKnowledge(new KnowledgeBase()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        var anchor = Newtonsoft.Json.Linq.JObject.Parse(File.ReadAllText(journal))["Entries"]![0]!["StagePath"]!.ToString();
        var anchorBytes = File.ReadAllBytes(anchor);
        var journalBytes = File.ReadAllBytes(journal);
        ScannerStateTransaction.TestHook = stage => { if (stage == "anchor-cleanup:0") throw new IOException("injected anchor cleanup failure"); };
        try { Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge())); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.False(File.Exists(target));
        Assert.Equal(anchorBytes, File.ReadAllBytes(anchor));
        Assert.Equal(journalBytes, File.ReadAllBytes(journal));
        _ = new KnowledgeReviewer(_root).LoadKnowledge();
        Assert.False(File.Exists(journal));
        Assert.False(File.Exists(anchor));
    }

    [Fact]
    public void Recovery_ExternallyReplacedIdenticalJournalIsNotDeleted()
    {
        var target = Path.Combine(_root, "knowledge_base.json");
        var journal = Path.Combine(_root, ".scanner-review.journal");
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("interrupt"); };
        try { Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).SaveKnowledge(new KnowledgeBase()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        var originalTarget = File.ReadAllBytes(target);
        var originalJournal = File.ReadAllBytes(journal);
        var external = Path.Combine(_root, "external-journal");
        File.WriteAllBytes(external, originalJournal);
        File.Move(external, journal, true);
        var error = Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge());
        Assert.True(error != null && File.Exists(journal) && originalJournal.SequenceEqual(File.ReadAllBytes(journal)) &&
                    File.Exists(target) && originalTarget.SequenceEqual(File.ReadAllBytes(target)),
            "An externally replaced identical journal must be refused without deleting it or changing the target.");
    }

    [Fact]
    public void CommittedState_AnchorCleanupFailureReportsPartialSuccess()
    {
        var target = Path.Combine(_root, "knowledge_base.json");
        ScannerStateTransaction.TestHook = stage => { if (stage == "anchor-cleanup:0") throw new IOException("injected cleanup failure"); };
        Exception? error;
        try { error = Record.Exception(() => new KnowledgeReviewer(_root).SaveKnowledge(new KnowledgeBase())); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.NotNull(error);
        Assert.Contains("committed", error!.ToString(), StringComparison.OrdinalIgnoreCase);
        Assert.True(File.Exists(target));
        Assert.False(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        Assert.Single(Directory.GetFiles(_root, "*.scanner-new"));
        _ = new KnowledgeReviewer(_root).LoadKnowledge();
    }

    [Fact]
    public async Task InterruptedCreation_ReplacedWithIdenticalBytesIsNotDeleted()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "created:0" or "rollback:0") throw new IOException("injected interruption"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        var target = Path.Combine(_root, "knowledge_base.json");
        var external = Path.Combine(_root, "external.json");
        var bytes = File.ReadAllBytes(target);
        File.WriteAllBytes(external, bytes);
        File.Move(external, target, true);
        Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge()));
        Assert.Equal(bytes, File.ReadAllBytes(target));
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
    }

    [Fact]
    public async Task InterruptedBeforePublish_RecoversPreparedOwnedFiles()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "journal-published" or "rollback:0" or "rollback:1") throw new IOException("injected interruption"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        _ = new KnowledgeReviewer(_root).LoadKnowledge();
        Assert.False(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        Assert.Empty(Directory.GetFiles(_root, "*.scanner-new"));
        Assert.False(File.Exists(Path.Combine(_root, "knowledge_base.json")));
        Assert.False(File.Exists(Path.Combine(_root, "reviewed_state.json")));
    }

    [Fact]
    public async Task ConcurrentExternalCreateDuringPublication_IsNotOverwritten()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var target = Path.Combine(_root, "knowledge_base.json");
        ScannerStateTransaction.TestHook = stage => { if (stage == "journal-published") File.WriteAllText(target, "{\"external\":[]}"); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.Equal("{\"external\":[]}", File.ReadAllText(target));
        Assert.False(File.Exists(Path.Combine(_root, "reviewed_state.json")));
    }

    [Fact]
    public async Task FaultAfterFirstWrite_RestoresBothExactOriginals()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        var kbBefore = File.ReadAllBytes(knowledge);
        var stateBefore = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage == "written:0") throw new IOException("injected second write failure"); };
        Exception? error;
        try { error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new())); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.NotNull(error);
        Assert.Equal(kbBefore, File.ReadAllBytes(knowledge));
        Assert.Equal(stateBefore, File.ReadAllBytes(reviewed));
        Assert.False(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
    }

    [Fact]
    public async Task FailedRollback_LeavesJournalAndNextReaderRecovers()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        var kbBefore = File.ReadAllBytes(knowledge);
        var stateBefore = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "written:0" or "rollback:0") throw new IOException("injected failure: " + stage); };
        Exception? error;
        try { error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new())); }
        finally { ScannerStateTransaction.TestHook = null; }
        Assert.IsType<AggregateException>(error);
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
        Assert.NotEqual(kbBefore, File.ReadAllBytes(knowledge));
        _ = new KnowledgeReviewer(_root).LoadKnowledge();
        Assert.Equal(kbBefore, File.ReadAllBytes(knowledge));
        Assert.Equal(stateBefore, File.ReadAllBytes(reviewed));
        Assert.False(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
    }

    [Fact]
    public async Task FailedRollback_ExternalChangeRefusesRecoveryAndPreservesJournal()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        ScannerStateTransaction.TestHook = stage => { if (stage is "written:0" or "rollback:0") throw new IOException("injected failure: " + stage); };
        try { Assert.NotNull(await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()))); }
        finally { ScannerStateTransaction.TestHook = null; }
        File.WriteAllText(knowledge, "{\"external\":[]}");
        var external = File.ReadAllBytes(knowledge);
        Assert.NotNull(Record.Exception(() => new KnowledgeReviewer(_root).LoadKnowledge()));
        Assert.Equal(external, File.ReadAllBytes(knowledge));
        Assert.True(File.Exists(Path.Combine(_root, ".scanner-review.journal")));
    }

    [Fact]
    public async Task ReadLockFailure_ReleasesThenReviewRetriesSuccessfully()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{}");
        var kbBefore = File.ReadAllBytes(knowledge);
        var stateBefore = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var reviewer = new KnowledgeReviewer(_root);
        using (new FileStream(reviewed, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            Assert.NotNull(await Record.ExceptionAsync(() => reviewer.RunReviewPassAsync(new(), new())));
        Assert.Equal(kbBefore, File.ReadAllBytes(knowledge));
        Assert.Equal(stateBefore, File.ReadAllBytes(reviewed));
        await reviewer.RunReviewPassAsync(new(), new());
        Assert.Contains("new note", Assert.Single(reviewer.LoadKnowledge().GetEntries("type_2")).HumanNotes);
        Assert.Contains("new-comment", reviewer.LoadReviewed()["123"]);
    }

    [Fact]
    public async Task ReviewActuallyPersistsNewHumanNoteAndProgress()
    {
        using var server = new EmptyFeishuServer { IncludeNote = true };
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var reviewer = new KnowledgeReviewer(_root);
        await reviewer.RunReviewPassAsync(new(), new());
        Assert.Contains("new note", Assert.Single(reviewer.LoadKnowledge().GetEntries("type_2")).HumanNotes);
        Assert.Contains("new-comment", reviewer.LoadReviewed()["123"]);
    }

    [Fact]
    public async Task MissingFiles_ReviewInitializesAndCanRetry()
    {
        using var server = new EmptyFeishuServer();
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        var reviewer = new KnowledgeReviewer(_root);
        await reviewer.RunReviewPassAsync(new(), new());
        Assert.NotNull(reviewer.LoadKnowledge());
        Assert.NotNull(reviewer.LoadReviewed());
        await reviewer.RunReviewPassAsync(new(), new());
        Assert.True(File.Exists(Path.Combine(_root, "knowledge_base.json")));
        Assert.True(File.Exists(Path.Combine(_root, "reviewed_state.json")));
    }

    [Fact]
    public async Task LockedReviewedState_ReviewMustNotCommitKnowledge()
    {
        var knowledge = Path.Combine(_root, "knowledge_base.json");
        var reviewed = Path.Combine(_root, "reviewed_state.json");
        File.WriteAllText(knowledge, "{\"type_2\":[]}");
        File.WriteAllText(reviewed, "{\"item\":[\"comment\"]}");
        var beforeKnowledge = File.ReadAllBytes(knowledge);
        var beforeReviewed = File.ReadAllBytes(reviewed);
        using var server = new EmptyFeishuServer();
        FeishuMcpClient.McpUrl = server.Url;
        FeishuMcpClient.McpToken = "test-only";
        Exception? error;
        using (new FileStream(reviewed, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            error = await Record.ExceptionAsync(() => new KnowledgeReviewer(_root).RunReviewPassAsync(new(), new()));
        Assert.True(error != null && beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge)) && beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed)),
            $"Review must refuse a locked state before either write; error={error?.GetType().Name ?? "none"}, knowledgeUnchanged={beforeKnowledge.SequenceEqual(File.ReadAllBytes(knowledge))}, reviewedUnchanged={beforeReviewed.SequenceEqual(File.ReadAllBytes(reviewed))}");
    }

    public void Dispose()
    {
        FeishuMcpClient.McpUrl = _oldUrl;
        FeishuMcpClient.McpToken = string.Empty;
        Directory.Delete(_root, true);
    }

    private sealed class EmptyFeishuServer : IDisposable
    {
        private readonly TcpListener _listener = new(IPAddress.Loopback, 0);
        private readonly CancellationTokenSource _stop = new();
        private readonly Task _task;
        public string Url { get; }
        public Action? OnRequest { get; set; }
        public bool IncludeNote { get; set; }
        private int _requests;
        public int RequestCount => Volatile.Read(ref _requests);
        public EmptyFeishuServer()
        {
            _listener.Start();
            Url = $"http://127.0.0.1:{((IPEndPoint)_listener.LocalEndpoint).Port}/";
            _task = Serve();
        }
        private async Task Serve()
        {
            try
            {
                while (!_stop.IsCancellationRequested)
                {
                    using var client = await _listener.AcceptTcpClientAsync(_stop.Token);
                    using var stream = client.GetStream();
                    var buffer = new byte[8192];
                    var count = await stream.ReadAsync(buffer, _stop.Token);
                    if (count == 0) continue;
                    var request = ++_requests;
                    if (request == 1) OnRequest?.Invoke();
                    object data = new { data = new { } };
                    if (IncludeNote && request == 1)
                        data = new { data = new { items = new[] { new { moql_field_list = new object[] {
                            new { key = "work_item_id", value = new { long_value = "123" } },
                            new { key = "name", value = new { string_value = "fixture" } },
                            new { key = "field_d9a4cd", value = new { string_value = "[AI分析] type=2" } }
                        } } } } };
                    else if (IncludeNote && request == 3)
                        data = new { comments = new[] { new { comment_id = "new-comment", content = "new note" } } };
                    var body = Newtonsoft.Json.JsonConvert.SerializeObject(new { result = new { content = new[] { new { text = Newtonsoft.Json.JsonConvert.SerializeObject(data) } } } });
                    var response = Encoding.UTF8.GetBytes($"HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {Encoding.UTF8.GetByteCount(body)}\r\nConnection: close\r\n\r\n{body}");
                    await stream.WriteAsync(response, _stop.Token);
                }
            }
            catch (OperationCanceledException) { }
            catch (ObjectDisposedException) { }
            catch (SocketException) when (_stop.IsCancellationRequested) { }
        }
        public void Dispose()
        {
            _stop.Cancel();
            _listener.Stop();
            _task.GetAwaiter().GetResult();
            _stop.Dispose();
        }
    }
}
