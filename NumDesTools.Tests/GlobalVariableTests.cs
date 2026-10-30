using NumDesTools.Config;

namespace NumDesTools.Tests;

public class GlobalVariableTests
{
    private static string TmpPath(string name) =>
        Path.Combine(
            Path.GetTempPath(),
            "NumDesTools.Tests",
            "tmp",
            name
        );

    // H15: JSON 损坏时 ReadOrCreate 不应抛异常，应降级到默认值
    [Fact]
    public void ReadOrCreate_CorruptJson_DoesNotThrow()
    {
        var path = TmpPath("test_corrupt_config.json");
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        File.WriteAllText(path, "{ NOT VALID JSON !!! ");

        var gv = new GlobalVariable(path);

        Assert.NotNull(gv.Value);
        Assert.True(gv.Value.ContainsKey("LiteLLMModel"));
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
