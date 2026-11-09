namespace NumDesTools.Core.Tests;

using NumDesTools.Core.Simulation;

public sealed class SimulationPerformanceTests
{
    [Theory]
    [InlineData(31)]
    [InlineData(9001)]
    [InlineData(678)]
    public void Wheel_SeededFullOutputAndSelectionMatchOldBytes(int seed)
    {
        var points = Enumerable.Repeat(4d, 12).ToArray();
        var oldGenerate = new SimulationPerformanceRandom(seed);
        var oldSelect = new SimulationPerformanceRandom(seed + 1);
        var newGenerate = new SimulationPerformanceRandom(seed);
        var newSelect = new SimulationPerformanceRandom(seed + 1);
        var old = SimulationPerformanceOracle.Wheel(3, 2000, points, 4, 4, oldGenerate, oldSelect);
        var current = WheelSimulation.Run(new(3, 2000, points, 4, 4), newGenerate, newSelect);
        Assert.Equal(old.UniqueCount, current.UniqueCount);
        Assert.Equal(old.QualifiedCount, current.QualifiedCount);
        Assert.Equal(old.Rows.Keys, current.Rows.Select(row => row.UniqueIndex));
        Assert.Equal(10, current.Rows.Count);
        Assert.Equal(2000, current.AttemptCount);
        Assert.Equal(6000, newGenerate.DiceCalls);
        Assert.Equal(oldGenerate.DiceCalls, newGenerate.DiceCalls);
        Assert.Equal(old.QualifiedCount, newSelect.PriorityCalls);
        Assert.Equal(
            SimulationPerformanceOracle.CellsBytes(SimulationPerformanceOracle.WheelCells(old, 3)),
            SimulationPerformanceOracle.CellsBytes(current.Cells)
        );
    }

    [Fact]
    public void Wheel_StableTiesAndAtMostTenArePreserved()
    {
        var dice = Enumerable.Range(1, 12).SelectMany(value => new[] { 1, 6, value }).ToArray();
        var priorities = new int[12];
        var select = new SimulationPerformanceRandom([], priorities);
        var current = WheelSimulation.Run(
            new(3, 12, Enumerable.Repeat(4d, 12).ToArray(), 4, 4),
            new SimulationPerformanceRandom(dice),
            select
        );
        Assert.Equal(12, current.QualifiedCount);
        Assert.Equal(12, select.PriorityCalls);
        Assert.Equal(Enumerable.Range(0, 10), current.Rows.Select(row => row.UniqueIndex));
    }

    [Fact]
    public void Wheel_AllocationBudgetBelowQuarterOfLegacyMaterialization()
    {
        var points = Enumerable.Repeat(4d, 12).ToArray();
        Func<object> old = () =>
            SimulationPerformanceOracle.Wheel(
                3,
                8000,
                points,
                4,
                4,
                new SimulationPerformanceRandom(71),
                new SimulationPerformanceRandom(81)
            );
        Func<object> current = () =>
            WheelSimulation.Run(
                new(3, 8000, points, 4, 4),
                new SimulationPerformanceRandom(71),
                new SimulationPerformanceRandom(81)
            );
        var oldBytes = Allocated(old);
        var newBytes = Allocated(current);
        Assert.True(newBytes < oldBytes / 4, $"Allocation old={oldBytes}, new={newBytes} bytes.");
    }

    [Theory]
    [InlineData(4d, 4d, 4d)]
    [InlineData(5d, 5d, 5d)]
    [InlineData(-4d, -4d, -4d)]
    [InlineData(4d, 4.1d, 9d)]
    [InlineData(double.NaN, 0d, 10d)]
    [InlineData(double.PositiveInfinity, 0d, double.PositiveInfinity)]
    public void Wheel_AllFiltersAndEmptyPaddingMatchOld(
        double score,
        double minimum,
        double maximum
    )
    {
        var points = Enumerable.Repeat(score, 12).ToArray();
        var dice = new[] { 1, 6, 2, 1, 2, 3, 6, 6, 6, 6, 1, 2, 1, 6, 2 };
        var old = SimulationPerformanceOracle.Wheel(
            3,
            5,
            points,
            minimum,
            maximum,
            new SimulationPerformanceRandom(dice),
            new SimulationPerformanceRandom(81)
        );
        var current = WheelSimulation.Run(
            new(3, 5, points, minimum, maximum),
            new SimulationPerformanceRandom(dice),
            new SimulationPerformanceRandom(81)
        );
        Assert.Equal(old.QualifiedCount, current.QualifiedCount);
        Assert.Equal(
            SimulationPerformanceOracle.CellsBytes(SimulationPerformanceOracle.WheelCells(old, 3)),
            SimulationPerformanceOracle.CellsBytes(current.Cells)
        );
    }

    [Fact]
    public void Wheel_SharedRandomStillDrawsPrioritiesAfterEveryGenerationAttempt()
    {
        var points = Enumerable.Repeat(4d, 12).ToArray();
        var oldRandom = new SimulationPerformanceRandom(776);
        var newRandom = new SimulationPerformanceRandom(776);
        var old = SimulationPerformanceOracle.Wheel(3, 2000, points, 4, 4, oldRandom, oldRandom);
        var current = WheelSimulation.Run(new(3, 2000, points, 4, 4), newRandom, newRandom);
        Assert.Equal(oldRandom.PriorityCalls, newRandom.PriorityCalls);
        Assert.Equal(6000, newRandom.DiceCalls);
        Assert.Equal(
            SimulationPerformanceOracle.CellsBytes(SimulationPerformanceOracle.WheelCells(old, 3)),
            SimulationPerformanceOracle.CellsBytes(current.Cells)
        );
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public void Wheel_FewerThanTenKeepsRandomOrderAndLegacyNullStrings(int matches)
    {
        var dice = matches switch
        {
            0 => new[] { 2, 2 },
            1 => [1, 6],
            _ => [1, 6, 6, 1],
        };
        var select = new SimulationPerformanceRandom([], [7, 1]);
        var current = WheelSimulation.Run(
            new(2, dice.Length / 2, Enumerable.Repeat(6d, 12).ToArray(), 6, 6),
            new SimulationPerformanceRandom(dice),
            select
        );
        Assert.Equal(matches, current.Rows.Count);
        Assert.Equal(matches, select.PriorityCalls);
        if (matches == 2)
            Assert.Equal(new[] { 1, 0 }, current.Rows.Select(row => row.UniqueIndex));
        for (var row = matches; row < 10; row++)
            Assert.Equal("null,null", current.Cells[row, 0]);
    }

    [Fact]
    public void Wheel_ZeroAttemptsDoesNotDrawRandomNumbers()
    {
        var random = new SimulationPerformanceRandom([]);
        var result = WheelSimulation.Run(new(3, 0, new double[12], 0, 0), random, random);
        Assert.Empty(result.Rows);
        Assert.Equal(0, random.DiceCalls);
        Assert.Equal(0, random.PriorityCalls);
        Assert.Equal("null,null,null", result.Cells[9, 0]);
    }

    [Theory]
    [InlineData(3)]
    [InlineData(91)]
    [InlineData(701)]
    public void Alice_SeededOutputsMatchFrozenOldLogicByteForByte(int seed)
    {
        var rewards = Enumerable.Range(1, 24).ToArray();
        var oldRandom = new SimulationPerformanceRandom(seed);
        var newRandom = new SimulationPerformanceRandom(seed);
        var old = SimulationPerformanceOracle.Alice(3, 800, 2, rewards, [], [], 16, oldRandom);
        var current = NumDesTools.Core.Simulation.AliceSimulation.Run(
            new(3, 800, 2, rewards, [], [], 16),
            newRandom
        );
        Assert.Equal(old.UniqueCount, current.UniqueCount);
        Assert.Equal(800, current.AttemptCount);
        Assert.Equal(oldRandom.DiceCalls, newRandom.DiceCalls);
        Assert.Equal(2400, newRandom.DiceCalls);
        Assert.NotEmpty(old.Rows);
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
    public void Alice_ScriptedStrongAndSoftConstraintsPreserveLegacyQuirks()
    {
        var dice = new[] { 2, 3, 1, 4, 2, 3 };
        var current = NumDesTools.Core.Simulation.AliceSimulation.Run(
            new(
                2,
                3,
                1,
                Enumerable.Range(1, 24).ToArray(),
                [new(1, 2), new(3, 7)],
                [new(2, 1), new(5, 1), new(7, 0)],
                13
            ),
            new SimulationPerformanceRandom(dice)
        );
        Assert.Equal(
            new NumDesTools.Core.Simulation.AliceSimulationRow(0, "2,3", 13, 7),
            Assert.Single(current.Rows)
        );
    }

    [Fact]
    public void Alice_WrapLateStrongConstraintAndUncheckedGiftAreUnchanged()
    {
        var dice = new[] { 6, 6, 6, 6, 1, 6, 6, 6, 6 };
        var random = new SimulationPerformanceRandom(dice);
        var result = NumDesTools.Core.Simulation.AliceSimulation.Run(
            new(
                3,
                3,
                2,
                Enumerable.Repeat(int.MaxValue, 24).ToArray(),
                [new(48, 24)],
                [new(6, 1), new(12, 1), new(18, 1)],
                -4
            ),
            random
        );
        Assert.Equal(
            new NumDesTools.Core.Simulation.AliceSimulationRow(0, "6,6,6", -4, 24),
            Assert.Single(result.Rows)
        );
        Assert.Equal(9, random.DiceCalls);
    }

    [Fact]
    public void Alice_KeepsEveryResultAndDoesNotStopWhenAllSchemesSeen()
    {
        var random = new SimulationPerformanceRandom(457);
        var result = NumDesTools.Core.Simulation.AliceSimulation.Run(
            new(2, 1000, 2, Enumerable.Repeat(7, 24).ToArray(), [], [], 21),
            random
        );
        Assert.Equal(36, result.UniqueCount);
        Assert.Equal(36, result.Rows.Count);
        Assert.Equal(2000, random.DiceCalls);
        Assert.Equal(Enumerable.Range(0, 36), result.Rows.Select(row => row.UniqueIndex));
    }

    [Fact]
    public void Alice_WorkBudgetDoesNotBuildUnobservedTrajectories()
    {
        var result = NumDesTools.Core.Simulation.AliceSimulation.Run(
            new(3, 800, 9, Enumerable.Repeat(7, 24).ToArray(), [], [], 28),
            new SimulationPerformanceRandom(71)
        );
        Assert.True(
            result.EvaluatedLandings <= (long)result.UniqueCount * 4,
            $"Unobserved trajectory work: {result.EvaluatedLandings} landings for {result.UniqueCount} sequences."
        );
    }

    [Fact]
    public void Alice_AllocationBudgetBelowQuarterOfLegacyTrajectoryMaterialization()
    {
        var rewards = Enumerable.Range(1, 24).ToArray();
        Func<object> old = () =>
            SimulationPerformanceOracle.Alice(
                4,
                2000,
                3,
                rewards,
                [],
                [],
                -999,
                new SimulationPerformanceRandom(71)
            );
        Func<object> current = () =>
            NumDesTools.Core.Simulation.AliceSimulation.Run(
                new(4, 2000, 3, rewards, [], [], -999),
                new SimulationPerformanceRandom(71)
            );
        var oldBytes = Allocated(old);
        var newBytes = Allocated(current);
        Assert.True(newBytes < oldBytes / 4, $"Allocation old={oldBytes}, new={newBytes} bytes.");
    }

    internal static long Allocated(Func<object> action)
    {
        GC.KeepAlive(action());
        var start = GC.GetAllocatedBytesForCurrentThread();
        GC.KeepAlive(action());
        return GC.GetAllocatedBytesForCurrentThread() - start;
    }

    [Fact]
    public void Oracle_Unique_PreservesFirstSequenceOrderAndEveryAttempt()
    {
        var random = new SimulationPerformanceRandom([1, 2, 1, 2, 2, 1, 1, 2]);
        var rows = SimulationPerformanceOracle.Unique(2, 4, 6, random);
        Assert.Equal(new[] { "1,2", "2,1" }, rows.Select(row => string.Join(",", row)));
        Assert.Equal(8, random.DiceCalls);
    }

    [Fact]
    public void Oracle_Alice_PreservesFirstGift_MaxRollIndex_StrongAndFirstRollsSoftCounts()
    {
        var random = new SimulationPerformanceRandom([2, 3, 1, 4, 2, 3]);
        var result = SimulationPerformanceOracle.Alice(
            2,
            3,
            1,
            Enumerable.Range(1, 24).ToArray(),
            [new(1, 2), new(3, 7)],
            [new(2, 1), new(5, 1), new(7, 0)],
            13,
            random
        );
        var row = Assert.Single(result.Rows);
        Assert.Equal(new SimulationPerformanceOracle.AliceRow(0, "2,3", 13, 7), row);
        Assert.Equal(2, result.UniqueCount);
        Assert.Equal(6, random.DiceCalls);
    }

    [Fact]
    public void Oracle_Wheel_PreservesStablePriorityTiesAndNullPadding()
    {
        var generate = new SimulationPerformanceRandom([1, 6, 6, 1, 1, 6, 2, 6, 1, 2]);
        var select = new SimulationPerformanceRandom([], [4, 4]);
        var result = SimulationPerformanceOracle.Wheel(
            2,
            5,
            Enumerable.Repeat(6d, 12).ToArray(),
            6,
            6,
            generate,
            select
        );
        Assert.Equal(new[] { 0, 1 }, result.Rows.Keys);
        Assert.Equal(4, result.UniqueCount);
        Assert.Equal(2, result.QualifiedCount);
        Assert.Equal(10, generate.DiceCalls);
        Assert.Equal(2, select.PriorityCalls);
        var cells = SimulationPerformanceOracle.WheelCells(result, 2);
        Assert.Equal("1,6", cells[0, 0]);
        Assert.Equal("6,1", cells[1, 0]);
        for (var i = 2; i < 10; i++)
            Assert.Equal("null,null", cells[i, 0]);
    }
}
