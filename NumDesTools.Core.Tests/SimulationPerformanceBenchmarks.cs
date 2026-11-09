using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using NumDesTools.Core.Simulation;
using Xunit.Abstractions;

namespace NumDesTools.Core.Tests;

[CollectionDefinition("Simulation performance serialized", DisableParallelization = true)]
public sealed class SimulationPerformanceCollection;

// Seconds-scale synthetic compute-only probes. Times are evidence, NOT strict CI acceptance assertions.
[Collection("Simulation performance serialized")]
public sealed class SimulationPerformanceBenchmarks(ITestOutputHelper output)
{
    [Fact]
    public void BoundedOldNewProbe_RecordsRealElapsedAllocationAndByteEquality()
    {
        ProbeAlice("alice-selective", 4, 2000, Enumerable.Range(1, 24).ToArray(), 31);
        ProbeAlice("alice-complete-output", 3, 1000, Enumerable.Repeat(7, 24).ToArray(), 28);
        ProbeWheel();
    }

    private void ProbeAlice(string fixture, int rolls, int attempts, int[] rewards, int target)
    {
        var input = new AliceSimulationInput(rolls, attempts, 3, rewards, [], [], target);
        for (var sample = -1; sample < 5; sample++)
        {
            var oldRandom = new SimulationPerformanceRandom(731);
            var newRandom = new SimulationPerformanceRandom(731);
            var oldAction = () =>
                SimulationPerformanceOracle.Alice(
                    rolls,
                    attempts,
                    3,
                    rewards,
                    [],
                    [],
                    target,
                    oldRandom
                );
            var newAction = () => AliceSimulation.Run(input, newRandom);
            Measurement Old() =>
                Measure(
                    fixture,
                    "old",
                    sample,
                    attempts,
                    oldAction,
                    result => SimulationPerformanceOracle.AliceBytes(result.Rows),
                    result => (result.Rows.Count, result.UniqueCount),
                    oldRandom
                );
            Measurement New() =>
                Measure(
                    fixture,
                    "new",
                    sample,
                    attempts,
                    newAction,
                    result =>
                        SimulationPerformanceOracle.AliceBytes(
                            result.Rows.Select(row => new SimulationPerformanceOracle.AliceRow(
                                row.UniqueIndex,
                                row.Method,
                                row.Gift,
                                row.Steps
                            ))
                        ),
                    result => (result.Rows.Count, result.UniqueCount),
                    newRandom
                );
            Measurement old;
            Measurement current;
            if (sample % 2 == 0)
            {
                current = New();
                old = Old();
            }
            else
            {
                old = Old();
                current = New();
            }
            Assert.Equal(old.Sha256, current.Sha256);
            Assert.Equal(old.ResultCount, current.ResultCount);
            Assert.Equal(old.UniqueCount, current.UniqueCount);
            Assert.Equal(rolls * attempts, current.DiceCalls);
            Assert.True(current.ResultCount > 0);
            output.WriteLine(JsonSerializer.Serialize(old));
            output.WriteLine(JsonSerializer.Serialize(current));
        }
    }

    private void ProbeWheel()
    {
        var points = Enumerable.Repeat(3d, 12).ToArray();
        var input = new WheelSimulationInput(4, 4000, points, 3, 3);
        for (var sample = -1; sample < 5; sample++)
        {
            var oldGenerate = new SimulationPerformanceRandom(731);
            var newGenerate = new SimulationPerformanceRandom(731);
            var oldSelect = new SimulationPerformanceRandom(901);
            var newSelect = new SimulationPerformanceRandom(901);
            Measurement Old() =>
                Measure(
                    "wheel",
                    "old",
                    sample,
                    4000,
                    () =>
                    {
                        var result = SimulationPerformanceOracle.Wheel(
                            4,
                            4000,
                            points,
                            3,
                            3,
                            oldGenerate,
                            oldSelect
                        );
                        return (
                            Result: result,
                            Cells: SimulationPerformanceOracle.WheelCells(result, 4)
                        );
                    },
                    result => WheelBytes(result.Result.Rows.Keys, result.Cells),
                    result => (result.Result.Rows.Count, result.Result.UniqueCount),
                    oldGenerate,
                    oldSelect
                );
            Measurement New() =>
                Measure(
                    "wheel",
                    "new",
                    sample,
                    4000,
                    () => WheelSimulation.Run(input, newGenerate, newSelect),
                    result => WheelBytes(result.Rows.Select(row => row.UniqueIndex), result.Cells),
                    result => (result.Rows.Count, result.UniqueCount),
                    newGenerate,
                    newSelect
                );
            Measurement old;
            Measurement current;
            if (sample % 2 == 0)
            {
                current = New();
                old = Old();
            }
            else
            {
                old = Old();
                current = New();
            }
            Assert.Equal(old.Sha256, current.Sha256);
            Assert.Equal(old.PriorityCalls, current.PriorityCalls);
            Assert.Equal(16000, current.DiceCalls);
            Assert.Equal(10, current.ResultCount);
            output.WriteLine(JsonSerializer.Serialize(old));
            output.WriteLine(JsonSerializer.Serialize(current));
        }
    }

    private static byte[] WheelBytes(IEnumerable<int> indices, object[,] cells)
    {
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        foreach (var index in indices)
            writer.Write(index);
        writer.Write(SimulationPerformanceOracle.CellsBytes(cells));
        return stream.ToArray();
    }

    private static Measurement Measure<T>(
        string fixture,
        string version,
        int sample,
        int attempts,
        Func<T> action,
        Func<T, byte[]> serialize,
        Func<T, (int Count, int Unique)> describe,
        SimulationPerformanceRandom generate,
        SimulationPerformanceRandom? select = null
    )
    {
        var startBytes = GC.GetAllocatedBytesForCurrentThread();
        var start = Stopwatch.GetTimestamp();
        var result = action();
        var elapsed = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
        var allocated = GC.GetAllocatedBytesForCurrentThread() - startBytes;
        var description = describe(result);
        var sha256 = Convert.ToHexString(SHA256.HashData(serialize(result)));
        GC.KeepAlive(result);
        return new(
            fixture,
            version,
            sample,
            sample == -1 ? "first-observed-not-process-cold" : "warm",
            elapsed,
            allocated,
            attempts,
            description.Count,
            description.Unique,
            generate.DiceCalls,
            select?.PriorityCalls ?? 0,
            sha256
        );
    }

    private sealed record Measurement(
        string Fixture,
        string Version,
        int Sample,
        string Phase,
        double ElapsedMs,
        long AllocatedBytes,
        int Attempts,
        int ResultCount,
        int UniqueCount,
        int DiceCalls,
        int PriorityCalls,
        string Sha256
    );
}
