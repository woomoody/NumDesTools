using NumDesTools.Config;
using Newtonsoft.Json.Linq;
using System.Security.AccessControl;
using System.Security.Principal;

namespace NumDesTools.Tests;

[CollectionDefinition(nameof(GlobalVariableEnvironmentCollection), DisableParallelization = true)]
public class GlobalVariableEnvironmentCollection { }

[Collection(nameof(GlobalVariableEnvironmentCollection))]
public class GlobalVariableTests
{
    private static string TmpPath(string name) => TestEnvironment.UniquePath(name);

    [Fact]
    public void EnvironmentFallback_IsUsableButNeverWrittenByUnrelatedSaves()
    {
        const string sentinel = "synthetic-fallback-do-not-persist";
        var path = TmpPath("environment-fallback.json");
        Environment.SetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN", sentinel);
        try
        {
            var config = new GlobalVariable(path);
            Assert.Equal(sentinel, new AppConfig(config).Llm.ApiKey);

            config.Value["UnityProjectMap"] = "synthetic-map";
            config.SaveConfig();
            Assert.Equal("", (string?)JObject.Parse(File.ReadAllText(path))["LiteLLMApiKey"]);
            Assert.DoesNotContain(sentinel, File.ReadAllText(path));
            Assert.DoesNotContain(sentinel, File.ReadAllText(path + ".bak"));

            config.SaveValue("GitRootPath", "synthetic-root");
            Assert.DoesNotContain(sentinel, File.ReadAllText(path));
            Assert.DoesNotContain(sentinel, File.ReadAllText(path + ".bak"));
            Assert.Equal(sentinel, new AppConfig(config).Llm.ApiKey);
        }
        finally
        {
            Environment.SetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN", null);
        }
    }

    [Fact]
    public void ExplicitLlmKey_TakesPrecedenceAndCanBeSaved()
    {
        var path = TmpPath("explicit-key.json");
        Environment.SetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN", "synthetic-environment-key");
        try
        {
            var config = new GlobalVariable(path);
            var llm = new AppConfig(config).Llm;
            llm.ApiKey = "synthetic-explicit-key";
            config.SaveConfig();

            Assert.Equal("synthetic-explicit-key", llm.ApiKey);
            Assert.Equal("synthetic-explicit-key", new GlobalVariable(path).RuntimeLlmApiKey);
            Assert.DoesNotContain("synthetic-environment-key", File.ReadAllText(path));
            Assert.DoesNotContain("synthetic-environment-key", File.ReadAllText(path + ".bak"));
        }
        finally
        {
            Environment.SetEnvironmentVariable("ANTHROPIC_AUTH_TOKEN", null);
        }
    }

    [Fact]
    public void DefaultConfiguration_OutputAndWorkbookPathsStayInScratch()
    {
        Assert.Equal(TestEnvironment.ConfigPath, GlobalVariable.DefaultFilePath);
        var config = new GlobalVariable();

        Assert.Equal(Path.Combine(TestEnvironment.Root, "output"), new AppConfig(config).Paths.OutputRootPath);
        Assert.Equal(Path.Combine(TestEnvironment.Root, "source-tables"), config.Value["BasePath"]);
        Assert.Equal(Path.Combine(TestEnvironment.Root, "target-tables"), config.Value["TargetPath"]);
    }

    [Fact]
    public void SaveValue_LockedTarget_ThrowsWithoutChangingMemoryOrDisk()
    {
        var path = TmpPath("locked.json");
        var config = new GlobalVariable(path);
        config.SaveValue("GitRootPath", "original");
        var before = File.ReadAllBytes(path);

        // Reading remains possible, but replacing/renaming the open target is denied on Windows.
        using (var locked = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
        {
            Assert.ThrowsAny<IOException>(() => config.SaveValue("GitRootPath", "changed"));
            Assert.Equal("original", config.Value["GitRootPath"]);
        }

        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(path)!, "*.tmp"));
    }

    [Fact]
    public void ReadOrCreate_LockedForReading_PropagatesIoErrorWithoutResettingMemory()
    {
        var path = TmpPath("read-locked.json");
        var config = new GlobalVariable(path);
        config.SaveValue("GitRootPath", "keep-in-memory");
        var before = File.ReadAllBytes(path);

        using (var locked = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
        {
            Assert.ThrowsAny<IOException>(() => config.ReadOrCreate());
            Assert.Equal("keep-in-memory", config.Value["GitRootPath"]);
        }

        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(path)!, "*.corrupt.*"));
        var diagnostic = File.ReadAllText(TestEnvironment.ConfigDiagnosticsPath);
        Assert.Contains(path, diagnostic);
        Assert.Contains("read-or-create", diagnostic);
        Assert.Contains(TestEnvironment.ConfigDiagnosticsPath, diagnostic);
        Assert.Contains("CENT\\cent", diagnostic, StringComparison.OrdinalIgnoreCase);
    }

    public static IEnumerable<object[]> PlainStringCases()
    {
        yield return new object[] { new string('a', 30) + "\n" + new string('b', 30) };
        yield return new object[] { "\n\n" + new string('中', 80) + "\r\n\r\n末行\n" };
        yield return new object[] { new string('x', 5000) };
        yield return new object[] { "中文🙂é\t\\\"" + new string('界', 80) };
        yield return new object[] { "short\n\ntext" };
        yield return new object[] { "" };
    }

    [Theory]
    [MemberData(nameof(PlainStringCases))]
    public void SaveConfig_OrdinaryValues_AreJsonStringsAndRoundTripExactly(string value)
    {
        var path = TmpPath("strings.json");
        var config = new GlobalVariable(path);
        config.Value["TextFixture"] = value;
        config.SaveConfig();

        Assert.Equal(JTokenType.String, JObject.Parse(File.ReadAllText(path))["TextFixture"]!.Type);
        Assert.Equal(value, new GlobalVariable(path).Value["TextFixture"]);
    }

    [Fact]
    public void ReadOrCreate_LegacyTextArrays_ConcatenateWithoutGuessingNewlines_KeepListsSeparate()
    {
        var path = TmpPath("legacy.json");
        File.WriteAllText(path, """
            {
              "LegacyText": ["第一段", "", "second段"],
              "LegacyWithNewline": ["a\n", "b"],
              "NormaKeyList": ["custom-normal"],
              "SpecialKeyList": ["custom-special"],
              "CoupleKeyList": [{"Left": "<", "Right": ">"}]
            }
            """);

        var config = new GlobalVariable(path);
        Assert.Equal("第一段second段", config.Value["LegacyText"]);
        Assert.Equal("a\nb", config.Value["LegacyWithNewline"]);
        Assert.Contains("custom-normal", config.NormaKeyList);
        Assert.Contains("custom-special", config.SpecialKeyList);
        Assert.Contains(new GlobalVariable.CoupleKey("<", ">"), config.CoupleKeyList);
        foreach (var key in new[] { "NormaKeyList", "SpecialKeyList", "CoupleKeyList" })
            Assert.False(config.Value.ContainsKey(key), $"List field {key} must not enter the scalar dictionary.");

        config.SaveConfig();
        var saved = JObject.Parse(File.ReadAllText(path));
        Assert.Equal(JTokenType.String, saved["LegacyText"]!.Type);
        Assert.Equal(JTokenType.Array, saved["NormaKeyList"]!.Type);
        Assert.Equal(JTokenType.Array, saved["SpecialKeyList"]!.Type);
        Assert.Equal(JTokenType.Array, saved["CoupleKeyList"]!.Type);
        Assert.Equal("第一段second段", new GlobalVariable(path).Value["LegacyText"]);
    }

    [Theory]
    [InlineData("NormaKeyList")]
    [InlineData("SpecialKeyList")]
    [InlineData("CoupleKeyList")]
    public void SaveValue_ListFields_AreNotScalarSettings(string key)
    {
        var path = TmpPath("reserved-list.json");
        var config = new GlobalVariable(path);
        var before = File.ReadAllBytes(path);

        Assert.Throws<ArgumentException>(() => config.SaveValue(key, "not a list"));

        Assert.False(config.Value.ContainsKey(key));
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void SaveValue_NewFileCreationFails_ThrowsWithoutChangingMemory()
    {
        var path = TmpPath("cannot-recreate.json");
        var config = new GlobalVariable(path);
        config.SaveValue("GitRootPath", "original");
        File.Delete(path);
        Directory.CreateDirectory(path); // Deterministic failure for the new-file move path.

        Assert.ThrowsAny<IOException>(() => config.SaveValue("GitRootPath", "changed"));

        Assert.Equal("original", config.Value["GitRootPath"]);
        Assert.True(Directory.Exists(path));
        Assert.Empty(Directory.GetFiles(Path.GetDirectoryName(path)!, "*.tmp"));
    }

    [Fact]
    public void ReadOrCreate_NewFileParentIsAFile_PropagatesCreationFailure()
    {
        var parent = TmpPath("blocked-parent");
        File.WriteAllText(parent, "do not replace");

        Assert.ThrowsAny<IOException>(() => new GlobalVariable(Path.Combine(parent, "new.json")));

        Assert.Equal("do not replace", File.ReadAllText(parent));
    }

    [Fact]
    public void SaveConfig_LockedTarget_PropagatesFailureAndPreservesDisk()
    {
        var path = TmpPath("save-config-locked.json");
        var config = new GlobalVariable(path);
        var before = File.ReadAllBytes(path);
        config.Value["GitRootPath"] = "unsaved edit";

        using (var locked = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            Assert.ThrowsAny<IOException>(config.SaveConfig);

        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.Equal("unsaved edit", config.Value["GitRootPath"]); // Caller-owned pending edit remains.
    }

    [Theory]
    [MemberData(nameof(PlainStringCases))]
    public void SaveValue_OrdinaryValues_RoundTripExactlyWithoutChangingOtherFields(string value)
    {
        var path = TmpPath("save-value.json");
        var config = new GlobalVariable(path);
        config.SaveValue("OtherField", "preserved");
        var before = File.ReadAllBytes(path);

        config.SaveValue("TextFixture", value);

        Assert.Equal(before, File.ReadAllBytes(path + ".bak"));
        Assert.Equal(value, config.Value["TextFixture"]);
        var reloaded = new GlobalVariable(path);
        Assert.Equal(value, reloaded.Value["TextFixture"]);
        Assert.Equal("preserved", reloaded.Value["OtherField"]);
    }

    [Fact]
    public void ReadOrCreate_CorruptJsonBackupDenied_PropagatesErrorWithoutResettingMemory()
    {
        var path = TmpPath("backup-denied.json");
        var config = new GlobalVariable(path);
        config.SaveValue("GitRootPath", "keep-in-memory");
        const string corrupt = "{ damaged input";
        File.WriteAllText(path, corrupt);

        // Only this test's GUID directory is affected; deny creating new backup/temp files,
        // not reading the existing config. Restore its exact original ACL in finally.
        var directory = new DirectoryInfo(Path.GetDirectoryName(path)!);
        var originalAcl = directory.GetAccessControl();
        var deniedAcl = directory.GetAccessControl();
        using var identity = WindowsIdentity.GetCurrent();
        deniedAcl.AddAccessRule(new FileSystemAccessRule(
            identity.User!, FileSystemRights.CreateFiles, AccessControlType.Deny));
        try
        {
            directory.SetAccessControl(deniedAcl);
            Assert.Throws<UnauthorizedAccessException>(config.ReadOrCreate);
            Assert.Equal("keep-in-memory", config.Value["GitRootPath"]);
            Assert.Equal(corrupt, File.ReadAllText(path));
        }
        finally
        {
            directory.SetAccessControl(originalAcl);
        }
    }

    [Theory]
    [InlineData("{ NOT VALID JSON !!! ")]
    [InlineData("")]
    [InlineData("null")]
    [InlineData("[]")]
    public void ReadOrCreate_CorruptJson_BacksUpOriginalBytesBeforeCreatingDefaults(string original)
    {
        var path = TmpPath("test_corrupt_config.json");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, original);
        var before = File.ReadAllBytes(path);

        var gv = new GlobalVariable(path);

        Assert.NotNull(gv.Value);
        Assert.True(gv.Value.ContainsKey("LiteLLMModel"));
        var backup = Assert.Single(Directory.GetFiles(Path.GetDirectoryName(path)!, "*.corrupt.*"));
        Assert.Equal(before, File.ReadAllBytes(backup));
        Assert.NotNull(JObject.Parse(File.ReadAllText(path)));
    }

    [Fact]
    public void ReadOrCreate_EmptyFile_DoesNotThrow()
    {
        var path = TmpPath("test_empty_config.json");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, "");

        var gv = new GlobalVariable(path);

        Assert.NotNull(gv.Value);
    }

    [Fact]
    public void ReadOrCreate_MissingFile_CreatesDefaults()
    {
        var path = TmpPath("test_missing_config_abc123.json");
        if (File.Exists(path))
            File.Delete(path);

        var gv = new GlobalVariable(path);

        Assert.NotNull(gv.Value);
        Assert.True(gv.Value.ContainsKey("LiteLLMModel"));
        Assert.True(File.Exists(path));
        File.Delete(path);
    }

    [Fact]
    public void BreakReminderThreshold_DefaultsTo2700Seconds()
    {
        var path = TmpPath("test_break_reminder_default.json");
        if (File.Exists(path))
            File.Delete(path);

        var gv = new GlobalVariable(path);

        Assert.Equal("2700", gv.Value["BreakReminderThresholdSeconds"]);
        Assert.Equal(TimeSpan.FromSeconds(2700), new AppConfig(gv).BreakReminder.Threshold);

        File.Delete(path);
    }

    [Fact]
    public void BreakReminderThreshold_InvalidValue_FallsBackToProductionDefault()
    {
        var path = TmpPath("test_break_reminder_invalid.json");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, "{\"BreakReminderThresholdSeconds\":\"not-a-number\"}");

        var gv = new GlobalVariable(path);

        Assert.Equal(2700, new AppConfig(gv).BreakReminder.ThresholdSeconds);

        File.Delete(path);
    }

    [Theory]
    [InlineData("0.5", 0.5)]
    [InlineData("1.5", 1.5)]
    public void BreakReminderThreshold_SupportsDecimalSeconds(string value, double expectedSeconds)
    {
        var path = TmpPath($"test_break_reminder_{value.Replace('.', '_')}.json");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, $"{{\"BreakReminderThresholdSeconds\":\"{value}\"}}");

        var gv = new GlobalVariable(path);

        Assert.Equal(expectedSeconds, new AppConfig(gv).BreakReminder.Threshold.TotalSeconds, 3);

        File.Delete(path);
    }

    [Fact]
    public void SaveValue_GitRootPath_RoundTripsUnicodeWindowsPath()
    {
        var path = TmpPath($"test_git_root_{Guid.NewGuid():N}.json");
        const string gitRoot = @"D:\研发\Excel表格";

        try
        {
            var config = new GlobalVariable(path);
            config.SaveValue("GitRootPath", gitRoot);

            var reloaded = new GlobalVariable(path);

            Assert.Equal(gitRoot, reloaded.Value["GitRootPath"]);
        }
        finally
        {
            if (File.Exists(path))
                File.Delete(path);
            if (File.Exists(path + ".bak"))
                File.Delete(path + ".bak");
        }
    }
}
