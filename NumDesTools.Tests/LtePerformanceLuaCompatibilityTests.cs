using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using NLua;
using Xunit;

namespace NumDesTools.Tests;

public sealed partial class LtePerformanceValidationTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Trace_LandmarkVirtualPairs_PreservesIteratorValuesAndVisitOrder(
        bool protectMetatable
    )
    {
        using var lua = CreateLua(
            """
            Tables={ActivityClientData={[1]={type=2},[12]={type=2}},LteData={[1]={},[12]={}}}
            local mt={
                __pairs=function()
                    -- Deliberately not key order; repeated keys may carry different virtual values.
                    local rows={{129,{bundleName='b',assetName='first'}},
                                {123,{bundleName='b',assetName='second'}},
                                {129,{bundleName='b',assetName='third'}},
                                {false,false},{999,{bundleName='b',assetName='unselected'}}}
                    local i=0
                    return function() i=i+1; local r=rows[i]; if r then return r[1],r[2] end end
                end}
            Tables.LandmarkBuilding=setmetatable({},mt)
            """
        );
        if (protectMetatable)
            lua.DoString("getmetatable(Tables.LandmarkBuilding).__metatable='locked'");

        var legacy = LegacyScript("IdTrace");
        var current = BuildTrace(Ids);
        var expected = CaptureLuaOutcome(lua, legacy);
        var actual = CaptureLuaOutcome(lua, current);
        RecordLuaParity(
            "landmark-virtual-pairs-" + protectMetatable,
            legacy,
            current,
            expected,
            actual
        );
        Assert.Equal("", expected.Exception);
        Assert.Equal(2, Regex.Matches(expected.Errors, "ERR_SCENE_MISSING:129:first").Count);
        Assert.Equal(2, Regex.Matches(expected.Errors, "ERR_SCENE_MISSING:123:second").Count);
        Assert.Equal(2, Regex.Matches(expected.Errors, "ERR_SCENE_MISSING:129:third").Count);
        Assert.DoesNotContain("unselected", expected.Errors);
        Assert.Equal(expected, actual);
    }

    [Theory]
    [InlineData("table", false)]
    [InlineData("table", true)]
    [InlineData("userdata", false)]
    [InlineData("userdata", true)]
    public void Validation_PlainTableWithTostringKey_PreservesLegacyFilteredRows(
        string keyType,
        bool protectMetatable
    )
    {
        using var lua = CreateLua("Tables={ActivityClientData={},Target={}}");
        if (keyType == "userdata")
        {
            lua["_filterKey"] = new FilterIdUserdataKey();
            lua.DoString("getmetatable(_filterKey).__tostring=function() return '1' end");
        }
        else
            lua.DoString("_filterKey=setmetatable({}, {__tostring=function() return '1' end})");
        Assert.Equal("1", (string)lua.DoString("return tostring(_filterKey)")[0]);
        if (protectMetatable)
            lua.DoString("getmetatable(_filterKey).__metatable='locked'");
        lua.DoString("Tables.ActivityClientData[_filterKey]={ref=9}");
        Assert.Equal(keyType, (string)lua.DoString("return type(_filterKey)")[0]);
        Assert.True((bool)lua.DoString("return getmetatable(Tables.ActivityClientData)==nil")[0]);

        var legacy = LegacyScript("Validation");
        var current = BuildValidation(Ids);
        var expected = CaptureLuaOutcome(lua, legacy);
        var actual = CaptureLuaOutcome(lua, current);
        RecordLuaParity(
            "filtered-key-" + keyType + "-" + protectMetatable,
            legacy,
            current,
            expected,
            actual
        );
        Assert.Equal("", expected.Exception);
        Assert.Contains("ActivityClientData|1|id|ERR_TYPE:number:" + keyType, expected.Errors);
        Assert.Contains("ActivityClientData|1|name|ERR_REQUIRED", expected.Errors);
        Assert.Contains("ActivityClientData|1|ref|ERR_REF:Tables.Target:9", expected.Errors);
        Assert.Equal(expected, actual);
    }

    [Theory]
    [InlineData("number")]
    [InlineData("string")]
    [InlineData("boolean")]
    public void Validation_PrimitiveKeyWithCustomTostring_PreservesLegacyFilteredRows(
        string keyType
    )
    {
        using var lua = CreateLua(
            """
            Tables={ActivityClientData={},Target={}}
            """
        );
        lua.DoString(
            keyType switch
            {
                "number" => "_filterKey=2",
                "boolean" => "_filterKey=false",
                _ => "_filterKey='not-the-id'",
            }
        );
        lua.DoString(
            "debug.setmetatable(_filterKey, {__tostring=function() return '1' end,__metatable={}})"
        );
        lua.DoString("Tables.ActivityClientData[_filterKey]={ref=9}");
        var legacy = LegacyScript("Validation");
        var current = BuildValidation(Ids);
        var expected = CaptureLuaOutcome(lua, legacy);
        var actual = CaptureLuaOutcome(lua, current);
        RecordLuaParity("primitive-key-" + keyType, legacy, current, expected, actual);
        Assert.Equal("", expected.Exception);
        Assert.Contains("ActivityClientData|1|name|ERR_REQUIRED", expected.Errors);
        Assert.Equal(expected, actual);
    }

    [Fact]
    public void Validation_MixedKeyKindsAndInvalidRow_PreservesPartialErrorsAndException()
    {
        using var lua = CreateLua(
            """
            Tables={ActivityClientData={[1]={ref=9},['1']={name=12},[12]=false,
                ['01']={ref=88},[true]={ref=7},[1.5]={ref=8}},Target={}}
            """
        );
        var legacy = LegacyScript("Validation");
        var current = BuildValidation(Ids);
        var expected = CaptureLuaOutcome(lua, legacy);
        var actual = CaptureLuaOutcome(lua, current);
        RecordLuaParity("mixed-keys-invalid-row", legacy, current, expected, actual);
        Assert.Contains("attempt to index a boolean value", expected.Exception);
        Assert.Equal(expected.Errors, actual.Errors);
        Assert.Equal(expected.Trace, actual.Trace);
        // Generated chunks necessarily have different source line numbers. Retain the
        // original exception text in evidence and compare only that location separately.
        Assert.Equal(WithoutChunkLine(expected.Exception), WithoutChunkLine(actual.Exception));
    }

    [Fact]
    public void Validation_NumericStringAndBooleanIds_PreservesDistinctKeysAndErrorOrder()
    {
        using var lua = CreateLua(
            """
            Tables={ActivityClientData={[1]={ref=1},['1']={ref=2},
                [true]={ref=3},['true']={ref=4},[false]={ref=5},['false']={ref=6},
                ['01']={ref=999},[1.5]={ref=888}},Target={}}
            """
        );
        const string frozenFilter = "local _filter = {[\"1\"]=true,[\"12\"]=true,[\"77\"]=true,}";
        var frozen = LegacyScript("Validation");
        Assert.Contains(frozenFilter, frozen);
        // Parameterize only the filter literal, not the frozen legacy algorithm.
        var legacy = frozen.Replace(
            frozenFilter,
            "local _filter = {[\"1\"]=true,[\"true\"]=true,[\"false\"]=true,}",
            StringComparison.Ordinal
        );
        var current = BuildValidation(["1", "true", "false"]);
        var expected = CaptureLuaOutcome(lua, legacy);
        var actual = CaptureLuaOutcome(lua, current);
        RecordLuaParity("numeric-string-boolean-ids", legacy, current, expected, actual);
        Assert.Equal("", expected.Exception);
        Assert.Equal(6, Regex.Matches(expected.Errors, "name\\|ERR_REQUIRED").Count);
        Assert.Contains("ERR_TYPE:number:boolean", expected.Errors);
        Assert.DoesNotContain("999", expected.Errors);
        Assert.DoesNotContain("888", expected.Errors);
        Assert.Equal(expected, actual);
    }

    private static string WithoutChunkLine(string exception) =>
        Regex.Replace(exception, @"(\[string ""chunk""\]):\d+:", "$1:<line>:");

    public sealed class FilterIdUserdataKey
    {
        public override string ToString() => "1";
    }

    private sealed record LuaOutcome(string Errors, string Trace, string Exception);

    private static LuaOutcome CaptureLuaOutcome(Lua lua, string script)
    {
        lua.DoString("_validation_errors={};_trace_log={}");
        var exception = "";
        try
        {
            lua.DoString(script);
        }
        catch (Exception e)
        {
            exception = e.GetType().FullName + ":" + e.Message;
        }
        return new LuaOutcome(Errors(lua), Trace(lua), exception);
    }

    private static void RecordLuaParity(
        string name,
        string legacyScript,
        string currentScript,
        LuaOutcome expected,
        LuaOutcome actual
    )
    {
        // Optional scratch evidence; ordinary test runs never resolve product rules or logs.
        var root = Environment.GetEnvironmentVariable("NUMDESTOOLS_LUA_EVIDENCE_DIR");
        if (string.IsNullOrEmpty(root))
            return;
        Directory.CreateDirectory(root);
        string Hash(string value) =>
            Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value))).ToLowerInvariant();
        File.WriteAllText(
            Path.Combine(root, name + "-legacy.lua"),
            legacyScript,
            new UTF8Encoding(false)
        );
        File.WriteAllText(
            Path.Combine(root, name + "-current.lua"),
            currentScript,
            new UTF8Encoding(false)
        );
        File.WriteAllText(
            Path.Combine(root, name + ".json"),
            JsonSerializer.Serialize(
                new
                {
                    expected,
                    actual,
                    equal = expected == actual,
                    semanticEqual = expected.Errors == actual.Errors
                        && expected.Trace == actual.Trace
                        && WithoutChunkLine(expected.Exception) == WithoutChunkLine(actual.Exception),
                    legacyScriptSha256 = Hash(legacyScript),
                    currentScriptSha256 = Hash(currentScript),
                },
                new JsonSerializerOptions { WriteIndented = true }
            ),
            new UTF8Encoding(false)
        );
    }
}
