using System.Reflection;
using System.Text;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using NumDesTools.Activity;

namespace NumDesTools.Tests;

[CollectionDefinition(nameof(ActivityRulesPathIsolationCollection), DisableParallelization = true)]
public sealed class ActivityRulesPathIsolationCollection;

[Collection(nameof(ActivityRulesPathIsolationCollection))]
public sealed class ActivityRulesPathIsolationTests
{
    private const string OverrideVariable = "NUMDESTOOLS_ACTIVITY_RULES_PATH";
    private const BindingFlags PrivateStatic = BindingFlags.NonPublic | BindingFlags.Static;

    [Theory]
    [InlineData(typeof(ActivityConfigValidator))]
    [InlineData(typeof(ActivityRulesUpdater))]
    public void Consumer_ExplicitOverride_UsesScratchPath(Type consumer)
    {
        var path = TestEnvironment.UniquePath("explicit-activity-rules.json");
        using var scope = new RulesPathScope(path);

        Assert.Equal(path, ConsumerPath(consumer));
    }

    [Theory]
    [InlineData(typeof(ActivityConfigValidator), null)]
    [InlineData(typeof(ActivityConfigValidator), "")]
    [InlineData(typeof(ActivityRulesUpdater), null)]
    [InlineData(typeof(ActivityRulesUpdater), "")]
    public void Consumer_UnsetOrEmptyOverride_PreservesDefaultWithoutFileAccess(
        Type consumer,
        string? value
    )
    {
        using var scope = new RulesPathScope(value);
        var expected = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
            "NumDesTools",
            "Config",
            "ActivityTableRules.json"
        );

        // Resolving this string must not probe, read, create or back up the real rules file.
        Assert.Equal(expected, ConsumerPath(consumer));
    }

    [Theory]
    [InlineData("LoadRulesHeadless")]
    [InlineData("LoadRules")]
    public void Validator_LoadRules_ActuallyReadsOnlyScratchJson(string loader)
    {
        var path = TestEnvironment.UniquePath("validator-rules.json");
        const string json = """
            {"tables":[{"name":"NDT_RULES_SCRATCH_SENTINEL","luaKey":"Tables.NdtScratch","fields":[]}]}
            """;
        File.WriteAllText(path, json, Encoding.UTF8);
        using var scope = new RulesPathScope(path);

        // Fail closed BEFORE invoking any consumer IO if its override wiring is absent.
        Assert.Equal(path, ConsumerPath(typeof(ActivityConfigValidator)));
        var rules = typeof(ActivityConfigValidator).GetMethod(loader, PrivateStatic)!.Invoke(null, null);

        Assert.NotNull(rules);
        var actual = JObject.Parse(JsonConvert.SerializeObject(rules));
        Assert.Equal("NDT_RULES_SCRATCH_SENTINEL", actual["tables"]![0]!["name"]!.Value<string>());
        Assert.Equal(json, File.ReadAllText(path, Encoding.UTF8));
    }

    [Fact]
    public void Updater_PatchRules_ActuallyReadsAndWritesOnlyScratchJson()
    {
        var path = TestEnvironment.UniquePath("updater-rules.json");
        File.WriteAllText(path, """{"typeTableMap":{"7":"Tables.Keep"}}""", Encoding.UTF8);
        using var scope = new RulesPathScope(path);

        // Never call PatchRulesJson until the scratch path has been verified in the live consumer.
        Assert.Equal(path, ConsumerPath(typeof(ActivityRulesUpdater)));
        var report = new StringBuilder();
        var inferred = new Dictionary<string, string>
        {
            ["7"] = "Tables.MustNotReplaceExisting",
            ["8"] = "Tables.NdtScratch",
        };
        var result = typeof(ActivityRulesUpdater)
            .GetMethod("PatchRulesJson", PrivateStatic)!
            .Invoke(null, [inferred, report]);

        Assert.Equal((1, 1), Assert.IsType<(int, int)>(result));
        var actual = JObject.Parse(File.ReadAllText(path, Encoding.UTF8));
        Assert.Equal("Tables.Keep", actual["typeTableMap"]!["7"]!.Value<string>());
        Assert.Equal("Tables.NdtScratch", actual["typeTableMap"]!["8"]!.Value<string>());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData("relative/../synthetic rules.json")]
    [InlineData("C:/scratch/synthetic rules.json")]
    public void SharedResolver_DefaultOrExplicitValue_IsReturnedWithoutFileAccess(string? value)
    {
        using var scope = new RulesPathScope(value);
        var expected = string.IsNullOrEmpty(value)
            ? Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                "NumDesTools",
                "Config",
                "ActivityTableRules.json"
            )
            : value;

        // Do not trim, normalize, expand or silently discard an explicit nonempty override.
        Assert.Equal(expected, ActivityRulesPath.Resolve());
        Assert.Equal(OverrideVariable, ActivityRulesPath.OverrideVariable);
    }

    [Fact]
    public void SharedResolver_AndBothConsumers_ReevaluateTheProcessOverride()
    {
        var first = TestEnvironment.UniquePath("first.json");
        var second = TestEnvironment.UniquePath("second.json");
        using var scope = new RulesPathScope(first);
        Assert.Equal(first, ActivityRulesPath.Resolve());
        Assert.Equal(first, ConsumerPath(typeof(ActivityConfigValidator)));
        Assert.Equal(first, ConsumerPath(typeof(ActivityRulesUpdater)));

        Environment.SetEnvironmentVariable(OverrideVariable, second);
        Assert.Equal(second, ActivityRulesPath.Resolve());
        Assert.Equal(second, ConsumerPath(typeof(ActivityConfigValidator)));
        Assert.Equal(second, ConsumerPath(typeof(ActivityRulesUpdater)));
    }

    [Fact]
    public void Validator_MissingExplicitScratchFile_DoesNotFallBackToDefault()
    {
        var path = TestEnvironment.UniquePath("absent-rules.json");
        using var scope = new RulesPathScope(path);
        Assert.Equal(path, ConsumerPath(typeof(ActivityConfigValidator)));

        var result = typeof(ActivityConfigValidator)
            .GetMethod("LoadRulesHeadless", PrivateStatic)!
            .Invoke(null, null);

        Assert.Null(result);
        Assert.False(File.Exists(path));
    }

    private static string ConsumerPath(Type consumer) =>
        (string)consumer.GetProperty("RulesFilePath", PrivateStatic)!.GetValue(null)!;

    private sealed class RulesPathScope : IDisposable
    {
        private readonly string? _previous = Environment.GetEnvironmentVariable(OverrideVariable);

        public RulesPathScope(string? value) =>
            Environment.SetEnvironmentVariable(OverrideVariable, value);

        public void Dispose() => Environment.SetEnvironmentVariable(OverrideVariable, _previous);
    }
}
