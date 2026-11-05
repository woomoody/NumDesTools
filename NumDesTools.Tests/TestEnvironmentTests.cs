using System.Reflection;
using NumDesTools.Config;

namespace NumDesTools.Tests;

public class TestEnvironmentTests
{
    [Fact]
    public void SyntheticOoxmlTests_AreNotExcludedByLocalDataFilter()
    {
        var type = typeof(IncrementalOoxmlWriteBackTests);
        Assert.DoesNotContain(type.CustomAttributes, IsLocalData);
        var synthetic = type.GetMethods().Where(m => m.Name.StartsWith("TryWrite_"));
        Assert.NotEmpty(synthetic);
        foreach (var method in synthetic)
            Assert.DoesNotContain(method.CustomAttributes, IsLocalData);

        var benchmark = type.GetMethod("Perf_1000DirtyCells_Incremental_vs_Full_EPKPlus")!;
        Assert.Contains(benchmark.CustomAttributes, IsLocalData);
        Assert.False(string.IsNullOrWhiteSpace(benchmark.GetCustomAttribute<FactAttribute>()!.Skip));
    }

    private static bool IsLocalData(CustomAttributeData attribute) =>
        attribute.AttributeType == typeof(TraitAttribute)
        && Equals(attribute.ConstructorArguments[0].Value, "Category")
        && Equals(attribute.ConstructorArguments[1].Value, "LocalData");

    [Fact]
    public void DefaultConfiguration_UsesProcessScratchOverride()
    {
        // Guard BEFORE default construction: the RED run must not read/write user Documents.
        var resolver = typeof(GlobalVariable).GetProperty("DefaultFilePath", BindingFlags.Public | BindingFlags.Static);
        Assert.NotNull(resolver);
        Assert.Equal(TestEnvironment.ConfigPath, resolver.GetValue(null));

        var config = new GlobalVariable();
        Assert.Equal(TestEnvironment.ConfigPath, config.FilePath);
        Assert.True(File.Exists(config.FilePath));
        Assert.Equal("", config.Value["LiteLLMApiKey"]);
    }

    [Fact]
    public void PluginLog_WritesOnlyToProcessScratch()
    {
        var pathField = typeof(PluginLog).GetField("LogPath", BindingFlags.NonPublic | BindingFlags.Static);
        Assert.NotNull(pathField);
        // Guard before writing: an unsupported override must fail without logging to Documents.
        Assert.Equal(TestEnvironment.LogPath, pathField.GetValue(null));
        var marker = $"isolation-{Guid.NewGuid():N}";
        PluginLog.Write(marker);
        Assert.Contains(marker, File.ReadAllText(TestEnvironment.LogPath));
    }
}
