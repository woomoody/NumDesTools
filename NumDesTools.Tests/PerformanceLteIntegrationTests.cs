using System.Reflection;
using System.Reflection.Emit;
using NumDesTools.Battle;
using Xunit.Abstractions;

namespace NumDesTools.Tests;

public sealed class PerformanceLteIntegrationTests(ITestOutputHelper output)
{
    private const BindingFlags Methods = BindingFlags.Static | BindingFlags.NonPublic;
    private static readonly Dictionary<short, OpCode> Codes = typeof(OpCodes)
        .GetFields(BindingFlags.Public | BindingFlags.Static)
        .Where(f => f.FieldType == typeof(OpCode))
        .Select(f => (OpCode)f.GetValue(null)!)
        .ToDictionary(c => c.Value);

    [Fact]
    public void ExportPipeline_AllEightCallSites_ForwardOneTaskOwnedCollectRowContext()
    {
        // Read actual referenced production IL only. Never initialize/invoke LteData:
        // BaseSheet and its probe/write helpers can touch Excel, config and real files.
        var entry = Method("BaseSheet");
        var entryIl = Read(entry);
        var allocations = entryIl
            .Where(i =>
                i.Code == OpCodes.Newobj && i.Member?.DeclaringType == typeof(LteCollectRowContext)
            )
            .ToArray();
        Assert.True(
            allocations.Length == 1,
            $"BaseSheet must create exactly one task-owned CollectRow context; found {allocations.Length}."
        );
        var allocation = allocations[0];
        var allocationAt = entryIl.IndexOf(allocation);
        var local = Local(entryIl[allocationAt + 1], store: true);
        Assert.True(local >= 0, "The task context must be stored in a local, not a static field.");
        Assert.Single(entryIl, i => Local(i, store: true) == local);
        Assert.DoesNotContain(
            entryIl,
            i =>
                i.Code.FlowControl is FlowControl.Branch or FlowControl.Cond_Branch
                && i.Operand is int target
                && i.Offset > allocation.Offset
                && target <= allocation.Offset
        );

        var wrapper = Method("AnalyzeWildcard");
        AssertContextParameter(wrapper);
        Assert.True(wrapper.GetParameters()[^1].IsOptional);
        var append = Method("TryAppendByProbe");
        var update = Method("TryUpdateByProbe");
        AssertContextParameter(append);
        AssertContextParameter(update);

        var rowType = typeof(LteData).GetNestedType("RowWriteContext", BindingFlags.NonPublic);
        Assert.NotNull(rowType);
        var rowConstructor = Assert.Single(
            rowType.GetConstructors(BindingFlags.Instance | BindingFlags.Public),
            c => c.GetParameters().LastOrDefault()?.ParameterType == typeof(LteCollectRowContext)
        );
        var property = rowType.GetProperty("CollectRowContext");
        Assert.NotNull(property);
        Assert.Equal(typeof(LteCollectRowContext), property.PropertyType);
        var getter = property.GetMethod!;
        var field = Assert.Single(Read(getter), i => i.Code == OpCodes.Ldfld).Member;
        Assert.NotNull(field);
        var ctorIl = Read(rowConstructor);
        var fieldStore = Assert.Single(
            ctorIl,
            i => i.Code == OpCodes.Stfld && Equals(i.Member, field)
        );
        Assert.Equal(
            rowConstructor.GetParameters().Length,
            Argument(ctorIl[ctorIl.IndexOf(fieldStore) - 1])
        );

        // BaseSheet's two direct calculations and both probe calls/row context
        // must all load the exact same, never-reassigned local as their last arg.
        Assert.Equal(2, AssertForwarded(entry, wrapper, i => Local(i) == local));
        Assert.Equal(1, AssertForwarded(entry, append, i => Local(i) == local));
        Assert.Equal(1, AssertForwarded(entry, update, i => Local(i) == local));
        Assert.Equal(1, AssertForwarded(entry, rowConstructor, i => Local(i) == local));
        Assert.Equal(
            1,
            AssertForwarded(append, wrapper, i => Argument(i) == append.GetParameters().Length - 1)
        );
        Assert.Equal(
            3,
            AssertForwarded(update, wrapper, i => Argument(i) == update.GetParameters().Length - 1)
        );

        var write = Method("WriteRowData");
        var writeIl = Read(write);
        var writeCall = Assert.Single(writeIl, i => Equals(i.Member, wrapper));
        var writeAt = writeIl.IndexOf(writeCall);
        Assert.Equal(getter, writeIl[writeAt - 1].Member);
        Assert.Equal(0, Argument(writeIl[writeAt - 2]));
        Assert.Equal(2, Read(entry).Count(i => Equals(i.Member, write)));

        var core = typeof(LteCore).GetMethod(
            "AnalyzeWildcard",
            BindingFlags.Public | BindingFlags.Static
        )!;
        AssertContextParameter(core);
        Assert.Equal(
            1,
            AssertForwarded(wrapper, core, i => Argument(i) == wrapper.GetParameters().Length - 1)
        );
        foreach (var method in new[] { append, update, write, wrapper })
        {
            var il = Read(method);
            Assert.DoesNotContain(
                il,
                i =>
                    i.Code == OpCodes.Newobj
                    && i.Member?.DeclaringType == typeof(LteCollectRowContext)
            );
            Assert.DoesNotContain(il, i => i.Code == OpCodes.Starg || i.Code == OpCodes.Starg_S);
        }
        Assert.DoesNotContain(
            typeof(LteData).GetFields(
                BindingFlags.Static | BindingFlags.Public | BindingFlags.NonPublic
            ),
            f => f.FieldType == typeof(LteCollectRowContext)
        );
        output.WriteLine(
            "Actual production IL: 7 export AnalyzeWildcard sites + 1 Core wrapper site; one BaseSheet allocation; same local/argument/property through both probe paths and row writes."
        );
    }

    private static MethodInfo Method(string name) =>
        Assert.Single(typeof(LteData).GetMethods(Methods), m => m.Name == name);

    private static void AssertContextParameter(MethodInfo method) =>
        Assert.Equal(typeof(LteCollectRowContext), method.GetParameters()[^1].ParameterType);

    private static int AssertForwarded(
        MethodBase caller,
        MethodBase callee,
        Func<Instruction, bool> sameContext
    )
    {
        var il = Read(caller);
        var calls = il.Where(i =>
                (i.Code == OpCodes.Call || i.Code == OpCodes.Callvirt || i.Code == OpCodes.Newobj)
                && Equals(i.Member, callee)
            )
            .ToArray();
        Assert.NotEmpty(calls);
        foreach (var call in calls)
            Assert.True(
                sameContext(il[il.IndexOf(call) - 1]),
                $"{caller.Name} IL_{call.Offset:x4} -> {callee.Name} must forward the task's same context as final argument."
            );
        return calls.Length;
    }

    private static int Local(Instruction instruction, bool store = false)
    {
        var code = instruction.Code;
        var shortCodes = store
            ? new[] { OpCodes.Stloc_0, OpCodes.Stloc_1, OpCodes.Stloc_2, OpCodes.Stloc_3 }
            : new[] { OpCodes.Ldloc_0, OpCodes.Ldloc_1, OpCodes.Ldloc_2, OpCodes.Ldloc_3 };
        var index = Array.IndexOf(shortCodes, code);
        if (index >= 0)
            return index;
        return
            code == (store ? OpCodes.Stloc : OpCodes.Ldloc)
            || code == (store ? OpCodes.Stloc_S : OpCodes.Ldloc_S)
            ? (int)instruction.Operand!
            : -1;
    }

    private static int Argument(Instruction instruction)
    {
        var index = Array.IndexOf(
            new[] { OpCodes.Ldarg_0, OpCodes.Ldarg_1, OpCodes.Ldarg_2, OpCodes.Ldarg_3 },
            instruction.Code
        );
        return index >= 0 ? index
            : instruction.Code == OpCodes.Ldarg || instruction.Code == OpCodes.Ldarg_S
                ? (int)instruction.Operand!
            : -1;
    }

    private sealed record Instruction(int Offset, OpCode Code, object? Operand, MemberInfo? Member);

    private static List<Instruction> Read(MethodBase method)
    {
        var bytes = method.GetMethodBody()!.GetILAsByteArray()!;
        var result = new List<Instruction>();
        for (var p = 0; p < bytes.Length; )
        {
            var offset = p;
            short value = bytes[p++];
            if (value == 0xfe)
                value = unchecked((short)(0xfe00 | bytes[p++]));
            var code = Codes[value];
            object? operand = null;
            MemberInfo? member = null;
            switch (code.OperandType)
            {
                case OperandType.InlineNone:
                    break;
                case OperandType.ShortInlineVar:
                case OperandType.ShortInlineI:
                    operand = (int)bytes[p++];
                    break;
                case OperandType.InlineVar:
                    operand = (int)BitConverter.ToUInt16(bytes, p);
                    p += 2;
                    break;
                case OperandType.ShortInlineBrTarget:
                    var delta = (sbyte)bytes[p++];
                    operand = p + delta;
                    break;
                case OperandType.InlineBrTarget:
                    var displacement = BitConverter.ToInt32(bytes, p);
                    p += 4;
                    operand = p + displacement;
                    break;
                case OperandType.InlineSwitch:
                    var count = BitConverter.ToInt32(bytes, p);
                    p += 4 + count * 4;
                    break;
                case OperandType.InlineI8:
                case OperandType.InlineR:
                    p += 8;
                    break;
                case OperandType.InlineMethod:
                    member = method.Module.ResolveMethod(
                        BitConverter.ToInt32(bytes, p),
                        method.DeclaringType?.GetGenericArguments(),
                        method.IsGenericMethod ? method.GetGenericArguments() : null
                    );
                    p += 4;
                    break;
                case OperandType.InlineField:
                    member = method.Module.ResolveField(
                        BitConverter.ToInt32(bytes, p),
                        method.DeclaringType?.GetGenericArguments(),
                        method.IsGenericMethod ? method.GetGenericArguments() : null
                    );
                    p += 4;
                    break;
                default:
                    p += 4;
                    break;
            }
            if (code != OpCodes.Nop)
                result.Add(new Instruction(offset, code, operand, member));
        }
        return result;
    }
}
