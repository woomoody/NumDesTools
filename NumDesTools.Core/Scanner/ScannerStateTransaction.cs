using System.Text;
using Microsoft.Win32.SafeHandles;
using Newtonsoft.Json;

namespace NumDesTools.Scanner;

/// <summary>
/// Coordinates Scanner readers/writers only. Files are written in place under exclusive
/// handles; unrelated readers may observe mixed versions after a crash. Recovery refuses
/// ambiguous data instead of overwriting or deleting an unverified external change.
/// </summary>
internal sealed class ScannerStateTransaction
{
    private readonly string[] _paths;
    private readonly string _lockPath;
    private readonly string _journalPath;
    // Test-only fault checkpoint; production leaves this unset.
    internal static Action<string>? TestHook;

    internal ScannerStateTransaction(string lockPath, string journalPath, params string[] paths)
    {
        _paths = paths.Select(Path.GetFullPath).ToArray();
        _lockPath = Path.GetFullPath(lockPath);
        _journalPath = Path.GetFullPath(journalPath);
    }

    private sealed class Entry
    {
        public string Path { get; set; } = "";
        public byte[]? Before { get; set; }
        public byte[]? After { get; set; }
        public string? StagePath { get; set; } // retained identity anchor
        public string? PublishPath { get; set; } // pre-created name renamed to target
        public ScannerOwnedFile.Identity? Identity { get; set; }
    }

    private sealed class Journal
    {
        public int Version { get; set; } = 1;
        public List<Entry> Entries { get; set; } = [];
    }

    private FileStream Lock() => new(_lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);

    private static byte[]? ReadPath(string path)
    {
        try { return File.ReadAllBytes(path); }
        catch (FileNotFoundException) { return null; }
        catch (DirectoryNotFoundException) { return null; }
    }

    internal static T Decode<T>(byte[]? bytes, Func<T> initial, string path) where T : class
    {
        if (bytes == null) return initial();
        using var reader = new StreamReader(new MemoryStream(bytes), Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        try { return JsonConvert.DeserializeObject<T>(reader.ReadToEnd()) ?? throw new JsonSerializationException("State is null or empty."); }
        catch (JsonException ex) { throw new JsonSerializationException($"Invalid Scanner state: {path}", ex); }
    }

    internal byte[]?[] Read()
    {
        using var gate = Lock();
        RecoverLocked();
        return _paths.Select(ReadPath).ToArray();
    }

    internal void Write(byte[]?[] expected, byte[]?[] after)
    {
        if (expected.Length != _paths.Length || after.Length != _paths.Length) throw new ArgumentException("State transaction length mismatch.");
        using var gate = Lock();
        RecoverLocked();
        var streams = new FileStream?[_paths.Length];
        var pins = new SafeFileHandle?[_paths.Length];
        FileStream? journalStream = null;
        bool journalPublished = false;
        bool committed = false;
        var staged = new bool[_paths.Length];
        var attempted = new bool[_paths.Length];
        Journal? journal = null;
        try
        {
            // Acquire every existing target before publishing intent or mutating any target.
            for (int i = 0; i < _paths.Length; i++)
            {
                if (expected[i] == null)
                {
                    var current = ReadPath(_paths[i]);
                    if (current != null) throw new IOException($"State appeared during review: {_paths[i]}");
                    continue;
                }
                streams[i] = new FileStream(_paths[i], FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                if (!ReadStream(streams[i]!).SequenceEqual(expected[i]!))
                    throw new IOException($"State changed during review: {_paths[i]}");
            }
            journal = new Journal { Entries = _paths.Select((path, i) => new Entry { Path = path, Before = expected[i], After = after[i] }).ToList() };
            // Pre-create an owned file with known OS identity, before publishing the journal.
            // Its random sibling path is private to this transaction; a crash here leaves only an orphan.
            for (int i = 0; i < _paths.Length; i++)
            {
                if (expected[i] != null || after[i] == null) continue;
                var token = Guid.NewGuid().ToString("N");
                var stage = _paths[i] + "." + token + ".scanner-publish";
                var anchor = _paths[i] + "." + token + ".scanner-new";
                streams[i] = ScannerOwnedFile.Open(stage, create: true);
                staged[i] = true;
                WriteStream(streams[i]!, after[i]!);
                TestHook?.Invoke($"anchor-create:{i}");
                ScannerOwnedFile.CreateAnchor(anchor, stage);
                journal.Entries[i].StagePath = anchor;
                journal.Entries[i].PublishPath = stage;
                journal.Entries[i].Identity = ScannerOwnedFile.GetIdentity(streams[i]!);
                TestHook?.Invoke($"prepared:{i}");
            }
            journalStream = PublishJournal(journal);
            journalPublished = true;
            TestHook?.Invoke("journal-published");
            for (int i = 0; i < _paths.Length; i++)
            {
                if (!staged[i]) continue;
                ScannerOwnedFile.RenameNoOverwrite(streams[i]!, _paths[i]);
                TestHook?.Invoke($"created:{i}");
            }
            for (int i = 0; i < _paths.Length; i++)
            {
                if (after[i] == null) continue;
                attempted[i] = true;
                WriteStream(streams[i]!, after[i]!);
                TestHook?.Invoke($"written:{i}");
            }
            // Pin and validate all anchors while their target handles remain exclusive.
            for (int i = 0; i < streams.Length; i++)
            {
                if (!staged[i]) continue;
                var entry = journal.Entries[i];
                pins[i] = ScannerOwnedFile.OpenMetadata(entry.StagePath!);
                EnsureOwned(entry, streams[i]!, pins[i]!);
            }
            ScannerOwnedFile.DeleteByHandle(journalStream!);
            journalStream!.Dispose(); journalStream = null;
            journalPublished = false;
            committed = true;
            TestHook?.Invoke("journal-removed");
            for (int i = 0; i < streams.Length; i++)
            {
                if (!staged[i]) continue;
                streams[i]!.Dispose(); streams[i] = null;
                DeleteAnchor(journal.Entries[i], pins[i]!, i);
                pins[i]!.Dispose(); pins[i] = null;
            }
        }
        catch (Exception error)
        {
            if (committed)
                throw new IOException("Scanner state was committed, but anchor cleanup failed; do not blindly retry.", error);
            if (journalPublished)
            {
                var failures = new List<Exception>();
                for (int i = 0; i < streams.Length; i++)
                {
                    if (staged[i] && streams[i] != null)
                    {
                        try { TestHook?.Invoke($"rollback:{i}"); }
                        catch (Exception rollback) { failures.Add(rollback); }
                        continue;
                    }
                    if (!attempted[i] || streams[i] == null || expected[i] == null) continue;
                    try { TestHook?.Invoke($"rollback:{i}"); WriteStream(streams[i]!, expected[i]!); }
                    catch (Exception rollback) { failures.Add(rollback); }
                }
                if (failures.Count == 0)
                {
                    try
                    {
                        for (int i = 0; i < streams.Length; i++) { streams[i]?.Dispose(); streams[i] = null; pins[i]?.Dispose(); pins[i] = null; }
                        journalStream?.Dispose(); journalStream = null;
                        RecoverLocked();
                        journalPublished = false;
                    }
                    catch (Exception cleanup) { failures.Add(cleanup); }
                }
                if (failures.Count != 0)
                    throw new AggregateException($"Scanner state rollback incomplete; recovery journal retained: {_journalPath}", new[] { error }.Concat(failures));
            }
            throw;
        }
        finally
        {
            foreach (var pin in pins) pin?.Dispose();
            foreach (var stream in streams) stream?.Dispose();
            journalStream?.Dispose();
        }
    }

    private FileStream PublishJournal(Journal journal)
    {
        var temp = _journalPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        var stream = ScannerOwnedFile.Open(temp, create: true);
        try
        {
            var bytes = Encoding.UTF8.GetBytes(JsonConvert.SerializeObject(journal));
            stream.Write(bytes); stream.Flush(flushToDisk: true);
            ScannerOwnedFile.RenameNoOverwrite(stream, _journalPath);
            return stream;
        }
        catch
        {
            // Only the still-held private handle is ours; never delete a path by name.
            try { ScannerOwnedFile.DeleteByHandle(stream); } catch { }
            stream.Dispose();
            throw;
        }
    }

    private void RecoverLocked()
    {
        var snapshot = ReadPath(_journalPath);
        if (snapshot == null) return;
        using var journalHandle = ScannerOwnedFile.Open(_journalPath, create: false);
        var bytes = ReadStream(journalHandle);
        if (!bytes.SequenceEqual(snapshot)) throw new IOException($"Scanner recovery journal changed: {_journalPath}");
        var journal = Decode<Journal>(bytes, () => throw new IOException("Missing journal"), _journalPath);
        if (journal.Version != 1 || journal.Entries.Count != _paths.Length ||
            journal.Entries.Where((entry, i) => !string.Equals(entry.Path, _paths[i], StringComparison.OrdinalIgnoreCase)).Any())
            throw new IOException($"Invalid Scanner recovery journal: {_journalPath}");
        var streams = new FileStream?[_paths.Length];
        var pins = new SafeFileHandle?[_paths.Length];
        var onlyAnchor = new bool[_paths.Length];
        try
        {
            // Validate and lock every participant before changing any target.
            for (int i = 0; i < _paths.Length; i++)
            {
                var entry = journal.Entries[i];
                if (entry.Before == null)
                {
                    var targetExists = ReadPath(_paths[i]) != null;
                    if (entry.After == null)
                    {
                        if (targetExists) throw new IOException($"Ambiguous created file; recovery journal retained: {_journalPath}");
                        continue;
                    }
                    if (entry.Identity == null || entry.StagePath == null || entry.PublishPath == null)
                        throw new IOException($"Created file ownership cannot be proven; recovery journal retained: {_journalPath}");
                    var anchor = ValidatePrivatePath(entry.Path, entry.StagePath, ".scanner-new");
                    var stage = ValidatePrivatePath(entry.Path, entry.PublishPath, ".scanner-publish");
                    var anchorToken = anchor.Substring(entry.Path.Length + 1, 32);
                    var stageToken = stage.Substring(entry.Path.Length + 1, 32);
                    if (!string.Equals(anchorToken, stageToken, StringComparison.OrdinalIgnoreCase))
                        throw new IOException($"Invalid Scanner recovery paths: {_journalPath}");
                    var stageExists = ReadPath(stage) != null;
                    var anchorExists = ReadPath(anchor) != null;
                    if (targetExists && stageExists) throw new IOException($"Conflicting new target; recovery journal retained: {_journalPath}");
                    if (!anchorExists)
                    {
                        if (targetExists || stageExists) throw new IOException($"Scanner anchor missing; recovery journal retained: {_journalPath}");
                        continue; // a previous recovery removed both links
                    }
                    onlyAnchor[i] = !targetExists && !stageExists;
                    streams[i] = ScannerOwnedFile.Open(targetExists ? _paths[i] : stageExists ? stage : anchor, create: false);
                    pins[i] = ScannerOwnedFile.OpenMetadata(anchor);
                    EnsureOwned(entry, streams[i]!, pins[i]!);
                    continue;
                }
                streams[i] = new FileStream(_paths[i], FileMode.Open, FileAccess.ReadWrite, FileShare.None);
                var current = ReadStream(streams[i]!);
                if (entry.After == null || (!current.SequenceEqual(entry.Before) && !current.SequenceEqual(entry.After)))
                    throw new IOException($"State changed after interruption; recovery journal retained: {_journalPath}; target: {_paths[i]}");
            }
            for (int i = 0; i < _paths.Length; i++)
                if (streams[i] != null && journal.Entries[i].Before != null) WriteStream(streams[i]!, journal.Entries[i].Before!);
            for (int i = 0; i < _paths.Length; i++)
            {
                var entry = journal.Entries[i];
                if (entry.Before != null || streams[i] == null) continue;
                ScannerOwnedFile.DeleteByHandle(streams[i]!);
                streams[i]!.Dispose(); streams[i] = null;
                TestHook?.Invoke($"recovery-deleted:{i}");
                if (!onlyAnchor[i]) DeleteAnchor(entry, pins[i]!, i);
                pins[i]!.Dispose(); pins[i] = null;
                TestHook?.Invoke($"recovery-anchor-deleted:{i}");
            }
            ScannerOwnedFile.DeleteByHandle(journalHandle);
        }
        finally
        {
            foreach (var pin in pins) pin?.Dispose();
            foreach (var stream in streams) stream?.Dispose();
        }
    }

    private string ValidatePrivatePath(string target, string value, string suffix)
    {
        var full = Path.GetFullPath(value);
        var prefix = target + ".";
        if (!full.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) || !full.EndsWith(suffix, StringComparison.OrdinalIgnoreCase) ||
            full.Length != prefix.Length + 32 + suffix.Length ||
            !Guid.TryParseExact(full.Substring(prefix.Length, 32), "N", out _))
            throw new IOException($"Invalid Scanner recovery path: {_journalPath}");
        return full;
    }

    private static void EnsureOwned(Entry entry, FileStream stream, SafeFileHandle pin)
    {
        if (entry.Identity == null || entry.After == null ||
            !ScannerOwnedFile.Same(ScannerOwnedFile.GetIdentity(pin), entry.Identity) ||
            !ScannerOwnedFile.Same(ScannerOwnedFile.GetIdentity(stream), entry.Identity) ||
            !ReadStream(stream).SequenceEqual(entry.After))
            throw new IOException($"Scanner created file identity or bytes changed; recovery refused: {entry.Path}");
    }

    private static void DeleteAnchor(Entry entry, SafeFileHandle pin, int index)
    {
        TestHook?.Invoke($"anchor-cleanup:{index}");
        using var anchor = ScannerOwnedFile.Open(entry.StagePath!, create: false);
        EnsureOwned(entry, anchor, pin);
        ScannerOwnedFile.DeleteByHandle(anchor);
    }

    private static byte[] ReadStream(FileStream stream)
    {
        stream.Position = 0;
        using var output = new MemoryStream();
        stream.CopyTo(output);
        return output.ToArray();
    }

    private static void WriteStream(FileStream stream, byte[] bytes)
    {
        stream.Position = 0;
        if (TestHook != null && bytes.Length > 1)
        {
            int first = bytes.Length / 2;
            stream.Write(bytes, 0, first);
            stream.Flush(flushToDisk: true);
            TestHook("write-partial");
            stream.Write(bytes, first, bytes.Length - first);
        }
        else stream.Write(bytes);
        stream.SetLength(bytes.Length);
        stream.Flush(flushToDisk: true);
        if (!ReadStream(stream).SequenceEqual(bytes)) throw new IOException("Scanner state readback failed.");
    }
}
