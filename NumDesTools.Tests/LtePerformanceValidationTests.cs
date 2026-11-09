using System.Diagnostics;
using System.IO;
using System.Reflection;
using Newtonsoft.Json;
using NLua;
using NumDesTools.Activity;
using Xunit;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed partial class LtePerformanceValidationTests(ITestOutputHelper output)
{
    private const string Rules = """
        {"tables":[
          {"name":"ActivityClientData","luaKey":"Tables.ActivityClientData","keyField":"id","fields":[
            {"name":"id","required":true,"type":"number"},
            {"name":"name","required":true,"type":"string"},
            {"name":"ref","type":"number","refTable":"Tables.Target"}]},
          {"name":"Target","luaKey":"Tables.Target","fields":[]},
          {"name":"Missing","luaKey":"Tables.Missing","fields":[]}]}
        """;
    private static readonly HashSet<string> Ids = ["1", "12", "77"];

    [Fact]
    public void Validation_FilteredId_UsesRawRowLookupsAfterKeyOnlyCompatibilityScan()
    {
        var script = BuildValidation(["1"]);
        using var lua = CreateLua(
            """
            Tables = { ActivityClientData = {}, Target = {} }
            for i=1,2000 do Tables.ActivityClientData[i] = {name='ok',ref=0} end
            Tables.ActivityClientData[1] = {ref=99}
            local originalPairs = pairs
            _targetVisits = 0
            pairs = function(t)
                local iter,state,key = originalPairs(t)
                if t ~= Tables.ActivityClientData then return iter,state,key end
                return function(s,k)
                    local nk,nv = iter(s,k)
                    if nk ~= nil then _targetVisits = _targetVisits+1 end
                    return nk,nv
                end,state,key
            end
            """
        );
        lua.DoString(script);
        Assert.Equal(
            "Missing||_load|ERR_TABLE_NOT_LOADED\nActivityClientData|1|name|ERR_REQUIRED\nActivityClientData|1|ref|ERR_REF:Tables.Target:99",
            Errors(lua)
        );
        // Compatibility requires walking key types with next; this count deliberately
        // asserts that ordinary tables still avoid the legacy pairs/row-filter traversal.
        Assert.Equal(0L, Convert.ToInt64(lua["_targetVisits"]));
    }

    private static Lua CreateLua(string fixture)
    {
        var lua = new Lua();
        lua.DoString(
            "_validation_errors={}; _trace_log={}; _cs_code_root='fixture'; _cs_file_exists=function() return false end"
        );
        lua.DoString(fixture);
        return lua;
    }

    private static string Errors(Lua lua) =>
        (string)lua.DoString("return table.concat(_validation_errors, '\\n')")[0];

    private static string Trace(Lua lua) =>
        (string)lua.DoString("return table.concat(_trace_log, '\\n')")[0];

    private static string BuildValidation(HashSet<string> ids)
    {
        var type = typeof(ActivityConfigValidator);
        var rulesType = type.GetNestedType("RulesRoot", BindingFlags.NonPublic)!;
        var rules = JsonConvert.DeserializeObject(Rules, rulesType)!;
        return (string)
            type.GetMethod("BuildValidationScript", BindingFlags.Static | BindingFlags.NonPublic)!
                .Invoke(null, [rules, ids])!;
    }

    private static string BuildTrace(HashSet<string> ids)
    {
        var method = typeof(ActivityConfigValidator).GetMethod(
            "BuildIdTraceScript",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var args = method
            .GetParameters()
            .Select(p => Activator.CreateInstance(p.ParameterType))
            .ToArray();
        args[0] = ids;
        return (string)method.Invoke(null, args)!;
    }

    [Fact]
    public void Validation_NumericStringKeysAndMissingRows_ExactlyMatchesLegacyErrorOrder()
    {
        using var lua = CreateLua(
            """
            Tables = { ActivityClientData = {
                [1]={ref=88}, ['1']={name=12,ref='bad'},
                [12]={name='',ref=0}, ['12']={ref=99}, ['01']={ref=777},
                [1.5]={ref=888}, [999]={ref=666}}, Target={} }
            """
        );
        lua.DoString(LegacyScript("Validation"));
        var expected = Errors(lua);
        lua.DoString(BuildValidation(Ids));
        Assert.Equal(expected, Errors(lua));
        Assert.DoesNotContain("777", Errors(lua));
        Assert.DoesNotContain("888", Errors(lua));
    }

    [Fact]
    public void Trace_OverlappingAndRepeatedLandmarkPrefixes_ScansOnceWithoutChangingErrorsOrTrace()
    {
        using var lua = CreateLua(
            """
            Tables = {
                ActivityClientData = {[1]={type=2,activityID=1}, [12]={type=2,activityID=12}, [2]={type=2,activityID=12}},
                ActivityClientHierarchyGroupData = {[1]={hierarchyActivityIDs={100,101,102}}},
                ActivityClientHierarchyData = {[100]={activityIds=2}, [101]={activityIds=2,openConditions=5}},
                LteData = {[1]={}, [12]={}},
                LandmarkBuilding = {
                    [100]={bundleName='b',assetName='a'}, ['100s']={bundleName='b',assetName='b'},
                    [1200]={bundleName='b',assetName=''}, ['1200']={bundleName='b',assetName='c'},
                    ['12x']={}, [1999]={bundleName=''}, [9999]={bundleName='b',assetName='ignore'}, ['77x']=false}
            }
            local originalPairs = pairs
            _landmarkScans = 0
            pairs = function(t)
                if t == Tables.LandmarkBuilding then _landmarkScans = _landmarkScans+1 end
                return originalPairs(t)
            end
            """
        );
        lua.DoString(LegacyScript("IdTrace"));
        var expectedErrors = Errors(lua);
        var expectedTrace = Trace(lua);
        var oldScans = Convert.ToInt64(lua["_landmarkScans"]);
        lua.DoString("_validation_errors={}; _trace_log={}; _landmarkScans=0");
        lua.DoString(BuildTrace(Ids));
        Assert.Equal(expectedErrors, Errors(lua));
        Assert.Equal(expectedTrace, Trace(lua));
        output.WriteLine(
            $"LandmarkBuilding repeated/overlap fixture: scans {oldScans} -> {lua["_landmarkScans"]}; exact errors and trace unchanged"
        );
        Assert.Equal(1L, Convert.ToInt64(lua["_landmarkScans"]));
    }

    [Theory]
    [InlineData("ActivityClientData")]
    [InlineData("LteData")]
    [InlineData("LandmarkBuilding")]
    public void Trace_MissingTables_PreservesLegacyErrorAndTraceSequence(string missing)
    {
        using var lua = CreateLua(
            """
            Tables={ActivityClientData={[1]={type=2},[12]={type=2}},LteData={[1]={},[12]={}},
                LandmarkBuilding={[123]={bundleName='b',assetName='a'}}}
            """
        );
        lua.DoString("Tables['" + missing + "']=nil");
        lua.DoString(LegacyScript("IdTrace"));
        var expectedErrors = Errors(lua);
        var expectedTrace = Trace(lua);
        lua.DoString("_validation_errors={};_trace_log={}");
        lua.DoString(BuildTrace(Ids));
        Assert.Equal(expectedErrors, Errors(lua));
        Assert.Equal(expectedTrace, Trace(lua));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Validation_MetatablePairsAndMissingRawKeys_PreservesLegacyRows(
        bool protectMetatable
    )
    {
        using var lua = CreateLua(
            """
            Tables={Target={}, ActivityClientData=setmetatable({}, {
                __index=function() return {name='synthetic'} end,
                __pairs=function() return next, {[1]={ref=9},['12']={name=12}}, nil end})}
            """
        );
        if (protectMetatable)
            lua.DoString("getmetatable(Tables.ActivityClientData).__metatable='fixture'");
        lua.DoString(LegacyScript("Validation"));
        var expected = Errors(lua);
        lua.DoString(BuildValidation(Ids));
        Assert.Equal(expected, Errors(lua));
        // Without __pairs, __index must NOT invent a selected row that pairs never saw.
        lua.DoString(
            "Tables.ActivityClientData=setmetatable({}, {__index=function() return {ref=8} end})"
        );
        lua.DoString(LegacyScript("Validation"));
        expected = Errors(lua);
        lua.DoString(BuildValidation(Ids));
        Assert.Equal(expected, Errors(lua));
    }

    [Fact]
    public void ValidationAndLandmarks_BoundedRealLuaBenchmark_ReportsNativeAndManagedAllocation()
    {
        Benchmark(
            "filtered validation: 2001 rows x24",
            """
            Tables={ActivityClientData={[1]={name='ok',ref=0}},Target={}}
            for i=1000,2999 do Tables.ActivityClientData[i]={name='unused',ref=0} end
            """,
            LegacyScript("Validation"),
            BuildValidation(Ids),
            24
        );
        Benchmark(
            "landmarks: 2500 rows/18 activity visits x8",
            """
            Tables={ActivityClientData={[1]={type=2},[12]={type=2}},LteData={[1]={},[12]={}},
                ActivityClientHierarchyGroupData={[1]={hierarchyActivityIDs={}}},
                ActivityClientHierarchyData={},LandmarkBuilding={}}
            for i=1,16 do
                Tables.ActivityClientHierarchyGroupData[1].hierarchyActivityIDs[i]=i
                Tables.ActivityClientHierarchyData[i]={activityIds=12}
            end
            for i=999000,1001499 do Tables.LandmarkBuilding[i]={} end
            """,
            LegacyScript("IdTrace"),
            BuildTrace(Ids),
            8
        );
    }

    private void Benchmark(
        string name,
        string fixture,
        string legacy,
        string optimized,
        int repetitions
    )
    {
        using var lua = CreateLua(fixture);
        (
            long ManagedBytes,
            double NativeKiB,
            double RetainedKiB,
            double Ms,
            string Errors,
            string Trace
        ) Measure(string script)
        {
            using var function = lua.LoadString(
                "_validation_errors={};_trace_log={}\n" + script,
                "bounded-performance-fixture"
            );
            function.Call();
            var nativeBefore = Convert.ToDouble(
                lua.DoString(
                    "collectgarbage('collect');collectgarbage('stop');return collectgarbage('count')"
                )[0]
            );
            var managedBefore = GC.GetAllocatedBytesForCurrentThread();
            var watch = Stopwatch.StartNew();
            for (var i = 0; i < repetitions; i++)
                function.Call();
            watch.Stop();
            var managed = GC.GetAllocatedBytesForCurrentThread() - managedBefore;
            var nativeAfter = Convert.ToDouble(lua.DoString("return collectgarbage('count')")[0]);
            var retained =
                Convert.ToDouble(
                    lua.DoString(
                        "collectgarbage('restart');collectgarbage('collect');return collectgarbage('count')"
                    )[0]
                ) - nativeBefore;
            return (
                managed,
                nativeAfter - nativeBefore,
                retained,
                watch.Elapsed.TotalMilliseconds,
                Errors(lua),
                Trace(lua)
            );
        }
        var baseline = Measure(legacy);
        var current = Measure(optimized);
        output.WriteLine(
            $"{name}: legacy={baseline.Ms:F3} ms/{baseline.ManagedBytes} managed B/{baseline.NativeKiB:F2} Lua KiB alloc; optimized={current.Ms:F3} ms/{current.ManagedBytes} managed B/{current.NativeKiB:F2} Lua KiB alloc; Lua retained delta={current.RetainedKiB:F2} KiB"
        );
        Assert.Equal(baseline.Errors, current.Errors);
        Assert.Equal(baseline.Trace, current.Trace);
        // GC is stopped across repeated independent tasks. Allocation volume therefore
        // includes a fresh reference-only bucket vector each time (1500 matched keys in
        // the landmark fixture), not a retained table/row clone. Bound bytes per task,
        // then check post-collection retention independently.
        var referenceVectorBudgetKiB = repetitions * 2500 * 32 / 1024d;
        Assert.True(current.NativeKiB < baseline.NativeKiB + referenceVectorBudgetKiB);
        Assert.True(current.RetainedKiB < 16);
    }

    private static string LegacyScript(string name)
    {
        var root =
            Environment.GetEnvironmentVariable("NUMDESTOOLS_TEST_REPO_ROOT")
            ?? throw new InvalidOperationException(
                "Explicit repository root required for frozen Lua fixtures."
            );
        return File.ReadAllText(
            Path.Combine(
                root,
                "NumDesTools.Tests",
                "Fixtures",
                "LtePerformance",
                "Legacy" + name + ".lua"
            )
        );
    }
}
