namespace NumDesTools.Core.Simulation;

/// <param name="RollNumber">One-based landing index, as in the worksheet's strong constraints.</param>
public readonly record struct RollPositionConstraint(int RollNumber, int Position);

public readonly record struct PositionVisitConstraint(int Position, int Count);

/// <summary>Managed snapshot. Blank Excel cells must be normalized by the COM caller.</summary>
public sealed record AliceSimulationInput(
    int RollCount,
    int AttemptCount,
    int GridLoops,
    IReadOnlyList<int> Rewards,
    IReadOnlyList<RollPositionConstraint> ExactPositions,
    IReadOnlyList<PositionVisitConstraint> VisitCounts,
    int TargetGift
);

public sealed record AliceSimulationRow(int UniqueIndex, string Method, int Gift, int Steps);

public sealed record AliceSimulationOutput(
    IReadOnlyList<AliceSimulationRow> Rows,
    int AttemptCount,
    int UniqueCount,
    long EvaluatedLandings
);

/// <summary>Point scores are column 1 (zero based) of the old row dictionary, NOT column 2's average.</summary>
public sealed record WheelSimulationInput(
    int RollCount,
    int AttemptCount,
    IReadOnlyList<double> Points,
    double MinimumAverage,
    double MaximumAverage
);

public sealed record WheelSimulationRow(int UniqueIndex, string Method);

public sealed record WheelSimulationOutput(
    IReadOnlyList<WheelSimulationRow> Rows,
    object[,] Cells,
    int AttemptCount,
    int UniqueCount,
    int QualifiedCount
);
