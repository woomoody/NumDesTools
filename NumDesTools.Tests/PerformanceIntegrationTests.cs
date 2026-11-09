using System.Reflection;
using System.Reflection.Emit;
using ExcelDna.Integration;
using NumDesTools.Core.Simulation;

namespace NumDesTools.Tests;

/// <summary>
/// Wiring guard paired with SimulationPerformance's seeded output/attempt parity tests.
/// Inspect the real compiled entry points without starting Excel or reading user settings.
/// </summary>
public sealed class PerformanceIntegrationTests
{
    [Theory]
    [InlineData(nameof(PubMetToExcelFunc.AliceBigRicherDfs2), typeof(AliceSimulation))]
    [InlineData(nameof(PubMetToExcelFunc.LoopRunCac), typeof(WheelSimulation))]
    public void VisibleSimulationEntry_CallsTheVerifiedStreamingKernel(
        string entryName,
        Type kernel
    )
    {
        var entry = typeof(PubMetToExcelFunc).GetMethod(entryName)!;
        Assert.Contains(
            CalledMethods(entry),
            method => method.DeclaringType == kernel && method.Name == "Run"
        );
        Assert.DoesNotContain(CalledMethods(entry), method => method.Name == "UniqueRandomMethod");
    }

    [Fact]
    public void AddInUnload_ClearsBoundedLookupCache()
    {
        var map = typeof(NumDesAddIn).GetInterfaceMap(typeof(IExcelAddIn));
        var close = map.TargetMethods.Single(method =>
            method.Name.EndsWith("AutoClose", StringComparison.Ordinal)
        );
        Assert.Contains(
            CalledMethods(close),
            method => method.DeclaringType == typeof(LookupQueryCache) && method.Name == "Clear"
        );
    }

    [Fact]
    public void AddInUnload_StopsInteractionControllersAndDisposesBubble()
    {
        var close = typeof(NumDesAddIn)
            .GetInterfaceMap(typeof(IExcelAddIn))
            .TargetMethods.Single(method =>
                method.Name.EndsWith("AutoClose", StringComparison.Ordinal)
            );
        var calls = CalledMethods(close);
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType == typeof(CellHighlightController) && method.Name == "Shutdown"
        );
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType == typeof(CellGitHistoryController) && method.Name == "Disable"
        );
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType == typeof(CellGitHistoryTip)
                && method.Name == "DisposeInstance"
        );
    }

    [Fact]
    public void AddInLoad_RestoresInteractionControllersAfterHostInitialization()
    {
        var open = typeof(NumDesAddIn)
            .GetInterfaceMap(typeof(IExcelAddIn))
            .TargetMethods.Single(method =>
                method.Name.EndsWith("AutoOpen", StringComparison.Ordinal)
            );
        var calls = CalledMethods(open);
        var restore = calls
            .Select((method, index) => (method, index))
            .Single(pair =>
                pair.method.DeclaringType == typeof(NumDesAddIn)
                && pair.method.Name == "RestoreInteractionControllers"
            );
        Assert.Contains(
            calls.Take(restore.index),
            method => method.DeclaringType == typeof(AppServices) && method.Name == "Init"
        );
    }

    [Fact]
    public void OrdinaryHostShutdown_RetiresIntelliSenseWithoutClearingOtherOwnersApplication()
    {
        var shutdown = typeof(NumDesAddIn).GetMethod("OnBeginShutdown")!;
        Assert.Equal(typeof(NumDesAddIn), shutdown.DeclaringType);
        var calls = CalledMethods(shutdown);
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType?.Name == "IntelliSenseServerLifetime"
                && method.Name == "Uninstall"
        );
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType?.Name == "IntelliSenseServerLifetime"
                && method.Name == "CompleteUninstall"
        );
        Assert.Contains(
            calls,
            method =>
                method.Name == "OnBeginShutdown" && method.DeclaringType != typeof(NumDesAddIn)
        );
        Assert.DoesNotContain(calls, method => method.Name is "ReleaseComObjects" or "AutoClose");
    }

    [Fact]
    public void RibbonLoad_DoesNotEnableOptionalFeaturesBeforeAuthorizedHostInitialization()
    {
        var calls = CalledMethods(typeof(NumDesAddIn).GetMethod("OnLoad")!);
        Assert.DoesNotContain(
            calls,
            method =>
                method.Name == "Enable"
                && method.DeclaringType?.Name
                    is "CrosslightController"
                        or "CellGitHistoryController"
                        or "CellSelectChangeTip"
                        or "CellSelectChangePro"
        );
    }

    [Fact]
    public void AddInLoad_RestartsPaneLifetimeAndRestoresOptionalIntentAfterAuthorization()
    {
        var open = typeof(NumDesAddIn)
            .GetInterfaceMap(typeof(IExcelAddIn))
            .TargetMethods.Single(method =>
                method.Name.EndsWith("AutoOpen", StringComparison.Ordinal)
            );
        var calls = DirectlyCalledMethods(open);
        var paneStart = calls
            .Select((method, index) => (method, index))
            .SingleOrDefault(pair =>
                pair.method.DeclaringType?.Name == "NumDesCTP" && pair.method.Name == "Initialize"
            );
        Assert.NotNull(paneStart.method);
        var optional = calls
            .Select((method, index) => (method, index))
            .SingleOrDefault(pair =>
                pair.method.DeclaringType == typeof(NumDesAddIn)
                && pair.method.Name == "RestoreOptionalInteractionControllers"
            );
        Assert.NotNull(optional.method);
        Assert.Contains(calls.Take(optional.index), method => method.Name == "CheckRes");
        Assert.True(paneStart.index < optional.index);
    }

    [Fact]
    public void OrdinaryShutdown_AlsoStopsOptionalWindowsWithoutClearingTheBorrowedApplication()
    {
        var calls = CalledMethods(typeof(NumDesAddIn).GetMethod("OnBeginShutdown")!);
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType?.Name == "CellSelectChangeTip" && method.Name == "Disable"
        );
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType?.Name == "CellSelectChangeTip"
                && method.Name == "DisposeInstance"
        );
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType?.Name == "CrosslightController"
                && method.Name == "ShutdownAsync"
        );
        Assert.DoesNotContain(calls, method => method.Name is "ReleaseComObjects" or "AutoClose");
    }

    [Fact]
    public void AddInUnload_UsesTerminalSpotlightShutdownAndKeepsItsCompletionObservation()
    {
        var close = typeof(NumDesAddIn)
            .GetInterfaceMap(typeof(IExcelAddIn))
            .TargetMethods.Single(method =>
                method.Name.EndsWith("AutoClose", StringComparison.Ordinal)
            );
        Assert.Contains(
            CalledMethods(close),
            method =>
                method.DeclaringType?.Name == "CrosslightController"
                && method.Name == "ShutdownAsync"
        );
        Assert.NotNull(
            typeof(NumDesAddIn).GetField(
                "_spotlightObservation",
                BindingFlags.Instance | BindingFlags.NonPublic
            )
        );
    }

    [Fact]
    public void PaneCloseConfirmation_UsesTheOwnedMacroPathWithAnOwnerPredicate()
    {
        var method = typeof(NumDesAddIn).GetMethod(
            "ConfirmCtpClosedAsync",
            BindingFlags.Static | BindingFlags.NonPublic
        )!;
        var calls = CalledMethods(method).ToList();
        var state =
            method.GetCustomAttribute<System.Runtime.CompilerServices.AsyncStateMachineAttribute>();
        if (state != null)
            calls.AddRange(
                CalledMethods(
                    state.StateMachineType.GetMethod(
                        "MoveNext",
                        BindingFlags.Instance | BindingFlags.NonPublic
                    )!
                )
            );
        Assert.Contains(
            calls,
            target =>
                target.DeclaringType == typeof(NumDesCTP)
                && target.Name == "ConfirmClosedAsync"
                && target.GetParameters().Length == 4
        );
    }

    [Theory]
    [InlineData("ShutdownOwnedServices")]
    [InlineData("OnBeginShutdown")]
    public void Shutdown_FinalCollectionWaitsForNativeRetirement(string entry)
    {
        var method = typeof(NumDesAddIn).GetMethod(
            entry,
            BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic
        )!;
        Assert.Contains(
            CalledMethods(method),
            target =>
                target.DeclaringType?.Name == "ShutdownCompletion"
                && target.Name == "AfterRetirement"
        );
    }

    [Fact]
    public void IndexWorker_UsesOnlyTheCapturedManagedPathAndLifetime()
    {
        var work = typeof(NumDesAddIn).GetMethod(
            "StartOwnedIndexWork",
            BindingFlags.Static | BindingFlags.NonPublic
        );
        Assert.NotNull(work);
        Assert.Equal(
            typeof(ValueTuple<string, long>),
            Assert.Single(work.GetParameters()).ParameterType
        );
        var calls = CalledMethods(work);
        Assert.Contains(
            calls,
            method =>
                method.DeclaringType?.Name == "ExcelIndexManager"
                && method.Name == "StartForPathForLifetime"
        );
        Assert.DoesNotContain(
            calls,
            method => method.Name == "get_Path" || method.Name == "get_Application"
        );
    }

    [Theory]
    [InlineData("ShutdownOwnedServices")]
    [InlineData("OnBeginShutdown")]
    public void IndexOwner_StartsAtLoadAndStopsOnlyItsTicket(string shutdown)
    {
        var open = typeof(NumDesAddIn)
            .GetInterfaceMap(typeof(IExcelAddIn))
            .TargetMethods.Single(method =>
                method.Name.EndsWith("AutoOpen", StringComparison.Ordinal)
            );
        Assert.Contains(
            CalledMethods(open),
            method =>
                method.DeclaringType?.Name == "ExcelIndexManager" && method.Name == "BeginLifetime"
        );
        var end = typeof(NumDesAddIn).GetMethod(
            shutdown,
            BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic
        )!;
        Assert.Contains(
            CalledMethods(end),
            method =>
                method.DeclaringType?.Name == "ExcelIndexManager" && method.Name == "StopLifetime"
        );
    }

    private static IReadOnlyList<MethodBase> CalledMethods(MethodInfo method)
    {
        var result = new List<MethodBase>();
        var visited = new HashSet<MethodInfo>();
        void Visit(MethodInfo current)
        {
            if (!visited.Add(current))
                return;
            foreach (var target in DirectlyCalledMethods(current))
            {
                result.Add(target);
                // Cleanup stages are delegates in a small partial orchestrator. Follow
                // only this add-in's compiled methods/closures, never arbitrary libraries.
                if (target is MethodInfo next && IsAddInMethod(next.DeclaringType))
                    Visit(next);
            }
            var state = current
                .GetCustomAttribute<System.Runtime.CompilerServices.AsyncStateMachineAttribute>()
                ?.StateMachineType;
            if (
                state?.GetMethod(
                    "MoveNext",
                    BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public
                ) is
                { } body
            )
                Visit(body);
        }
        Visit(method);
        return result;
    }

    private static bool IsAddInMethod(Type? type) =>
        type == typeof(NumDesAddIn)
        || type?.DeclaringType != null && IsAddInMethod(type.DeclaringType);

    private static IReadOnlyList<MethodBase> DirectlyCalledMethods(MethodInfo method)
    {
        var codes = typeof(OpCodes)
            .GetFields(BindingFlags.Public | BindingFlags.Static)
            .Where(field => field.FieldType == typeof(OpCode))
            .Select(field => (OpCode)field.GetValue(null)!)
            .ToDictionary(code => unchecked((ushort)code.Value));
        var bytes = method.GetMethodBody()!.GetILAsByteArray()!;
        var result = new List<MethodBase>();
        for (var i = 0; i < bytes.Length; )
        {
            var first = bytes[i++];
            var value = first == 0xfe ? (ushort)(0xfe00 | bytes[i++]) : first;
            var code = codes[value];
            if (code.OperandType == OperandType.InlineMethod)
            {
                var target = method.Module.ResolveMethod(BitConverter.ToInt32(bytes, i));
                if (target != null)
                    result.Add(target);
            }
            i += code.OperandType switch
            {
                OperandType.InlineNone => 0,
                OperandType.ShortInlineBrTarget
                or OperandType.ShortInlineI
                or OperandType.ShortInlineVar => 1,
                OperandType.InlineVar => 2,
                OperandType.InlineI8 or OperandType.InlineR => 8,
                OperandType.InlineSwitch => 4 + BitConverter.ToInt32(bytes, i) * 4,
                _ => 4,
            };
        }
        return result;
    }
}
