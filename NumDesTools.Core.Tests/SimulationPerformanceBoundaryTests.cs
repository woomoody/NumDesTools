using NumDesTools.Core.Simulation;

namespace NumDesTools.Core.Tests;

public sealed class SimulationPerformanceBoundaryTests
{
    [Fact]
    public void Alice_UlongOverflowFallsBackToExactSequencesInsteadOfMergingKeys()
    {
        const int rolls = 25;
        var first = Digits(0, rolls, 6);
        var second = Digits((UInt128)1 << 64, rolls, 6);
        var dice = first.Concat(second).Concat(first).ToArray();
        var rewards = Enumerable.Repeat(1, 24).ToArray();
        var random = new SimulationPerformanceRandom(dice);
        var current = AliceSimulation.Run(new(rolls, 3, 2, rewards, [], [], 26), random);
        var old = SimulationPerformanceOracle.Alice(
            rolls,
            3,
            2,
            rewards,
            [],
            [],
            26,
            new SimulationPerformanceRandom(dice)
        );
        Assert.Equal(2, current.UniqueCount);
        Assert.Equal(75, random.DiceCalls);
        Assert.Equal(
            SimulationPerformanceOracle.AliceBytes(old.Rows),
            SimulationPerformanceOracle.AliceBytes(
                current.Rows.Select(row => new SimulationPerformanceOracle.AliceRow(
                    row.UniqueIndex,
                    row.Method,
                    row.Gift,
                    row.Steps
                ))
            )
        );
    }

    [Fact]
    public void Wheel_UlongOverflowFallbackPreservesDeduplicationAndSelectedOutput()
    {
        const int rolls = 20;
        var first = Enumerable.Repeat(1, rolls).ToArray();
        first[1] = 6;
        UInt128 key = 0;
        foreach (var die in first)
            key = key * 12 + (uint)(die - 1);
        var second = Digits(key + ((UInt128)1 << 64), rolls, 12);
        Assert.Contains(1, second);
        Assert.Contains(6, second);
        var dice = first.Concat(second).Concat(first).ToArray();
        var points = Enumerable.Repeat(12d, 12).ToArray();
        var current = WheelSimulation.Run(
            new(rolls, 3, points, 12, 12),
            new SimulationPerformanceRandom(dice),
            new SimulationPerformanceRandom([], [1, 0])
        );
        var old = SimulationPerformanceOracle.Wheel(
            rolls,
            3,
            points,
            12,
            12,
            new SimulationPerformanceRandom(dice),
            new SimulationPerformanceRandom([], [1, 0])
        );
        Assert.Equal(2, current.UniqueCount);
        Assert.Equal(2, current.QualifiedCount);
        Assert.Equal(new[] { 1, 0 }, current.Rows.Select(row => row.UniqueIndex));
        Assert.Equal(
            SimulationPerformanceOracle.CellsBytes(
                SimulationPerformanceOracle.WheelCells(old, rolls)
            ),
            SimulationPerformanceOracle.CellsBytes(current.Cells)
        );
    }

    [Theory]
    [InlineData(17)]
    [InlineData(18)]
    public void Wheel_CompactBoundaryAndTwoDigitFacesRoundTripExactly(int rolls)
    {
        var points = Enumerable.Repeat(12d, 12).ToArray();
        var old = SimulationPerformanceOracle.Wheel(
            rolls,
            80,
            points,
            12,
            12,
            new SimulationPerformanceRandom(31),
            new SimulationPerformanceRandom(81)
        );
        var current = WheelSimulation.Run(
            new(rolls, 80, points, 12, 12),
            new SimulationPerformanceRandom(31),
            new SimulationPerformanceRandom(81)
        );
        Assert.Equal(old.UniqueCount, current.UniqueCount);
        Assert.Equal(
            SimulationPerformanceOracle.CellsBytes(
                SimulationPerformanceOracle.WheelCells(old, rolls)
            ),
            SimulationPerformanceOracle.CellsBytes(current.Cells)
        );
    }

    [Theory]
    [InlineData(24)]
    [InlineData(25)]
    public void Alice_CompactBoundaryKeepsAllMethods(int rolls)
    {
        var rewards = Enumerable.Repeat(1, 24).ToArray();
        var old = SimulationPerformanceOracle.Alice(
            rolls,
            80,
            2,
            rewards,
            [],
            [],
            rolls + 1,
            new SimulationPerformanceRandom(31)
        );
        var current = AliceSimulation.Run(
            new(rolls, 80, 2, rewards, [], [], rolls + 1),
            new SimulationPerformanceRandom(31)
        );
        Assert.Equal(80, current.Rows.Count);
        Assert.Equal(
            SimulationPerformanceOracle.AliceBytes(old.Rows),
            SimulationPerformanceOracle.AliceBytes(
                current.Rows.Select(row => new SimulationPerformanceOracle.AliceRow(
                    row.UniqueIndex,
                    row.Method,
                    row.Gift,
                    row.Steps
                ))
            )
        );
    }

    [Theory]
    [InlineData(0, 1, 1, 24, 1)]
    [InlineData(2, -1, 1, 24, 1)]
    [InlineData(2, 1, 0, 24, 1)]
    [InlineData(24, 1, 1, 24, 1)]
    [InlineData(2, 1, 1, 23, 1)]
    [InlineData(2, 1, 1, 24, 0)]
    [InlineData(2, 1, 1, 24, 25)]
    public void Alice_InvalidSnapshotIsRejectedBeforeRandomConsumption(
        int rolls,
        int attempts,
        int loops,
        int rewardCount,
        int exactRoll
    )
    {
        var random = new SimulationPerformanceRandom(31);
        Assert.ThrowsAny<ArgumentException>(() =>
            AliceSimulation.Run(
                new(rolls, attempts, loops, new int[rewardCount], [new(exactRoll, 1)], [], 0),
                random
            )
        );
        Assert.Equal(0, random.DiceCalls);
    }

    [Theory]
    [InlineData(0, 1, 12)]
    [InlineData(2, -1, 12)]
    [InlineData(2, 1, 11)]
    public void Wheel_InvalidSnapshotIsRejectedBeforeRandomConsumption(
        int rolls,
        int attempts,
        int pointCount
    )
    {
        var random = new SimulationPerformanceRandom(31);
        Assert.ThrowsAny<ArgumentException>(() =>
            WheelSimulation.Run(new(rolls, attempts, new double[pointCount], 0, 0), random, random)
        );
        Assert.Equal(0, random.DiceCalls);
        Assert.Equal(0, random.PriorityCalls);
    }

    private static int[] Digits(UInt128 value, int length, int faces)
    {
        var result = new int[length];
        for (var i = length - 1; i >= 0; i--)
        {
            result[i] = (int)(value % (uint)faces) + 1;
            value /= (uint)faces;
        }
        Assert.Equal((UInt128)0, value);
        return result;
    }
}
