using System.Reflection;
using Xunit;

namespace NumDesTools.Core.Tests;

public class TestEnvironmentTests
{
    [Fact]
    public void RealTableTheory_IsExplicitlyLocalData_AndRequiresOptIn()
    {
        var method = typeof(NumDesTools.Tests.ConflictResolver.ConflictPerfAndXlsmTests)
            .GetMethod("ReadSheetNames_MatchesEpplusOnRealTables")!;
        Assert.Contains(method.CustomAttributes, attribute =>
            attribute.AttributeType == typeof(TraitAttribute)
            && Equals(attribute.ConstructorArguments[0].Value, "Category")
            && Equals(attribute.ConstructorArguments[1].Value, "LocalData"));
        var fact = method.GetCustomAttribute<FactAttribute>();
        Assert.NotNull(fact);
        if (Environment.GetEnvironmentVariable("NUMDESTOOLS_RUN_LOCAL_DATA") != "1")
            Assert.False(string.IsNullOrWhiteSpace(fact.Skip));
    }

    [Fact]
    public void PluginLog_WritesOnlyToProcessScratch()
    {
        var pathField = typeof(PluginLog).GetField("LogPath", BindingFlags.NonPublic | BindingFlags.Static);
        Assert.NotNull(pathField);
        Assert.Equal(TestEnvironment.LogPath, pathField.GetValue(null));
        var marker = $"core-isolation-{Guid.NewGuid():N}";
        PluginLog.Write(marker);
        Assert.Contains(marker, File.ReadAllText(TestEnvironment.LogPath));
        Assert.Equal(TestEnvironment.ConfigPath, Environment.GetEnvironmentVariable("NUMDESTOOLS_CONFIG_PATH"));
    }
}
