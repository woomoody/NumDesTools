namespace NumDesTools.Core.Simulation;

/// <summary>Exact legacy filters and stable random-priority selection, retaining only compact qualified keys.</summary>
public static class WheelSimulation
{
    public static WheelSimulationOutput Run(
        WheelSimulationInput input,
        Random generate,
        Random select
    )
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(generate);
        ArgumentNullException.ThrowIfNull(select);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(input.RollCount);
        ArgumentOutOfRangeException.ThrowIfNegative(input.AttemptCount);
        if (input.Points.Count != 12)
            throw new ArgumentException("Exactly 12 point scores are required.", nameof(input));
        var sampler = new UniqueSequenceSampler(input.RollCount, 12);
        var qualified = new List<QualifiedSequence>();
        for (var attempt = 0; attempt < input.AttemptCount; attempt++)
        {
            if (!sampler.TryGenerate(generate, out var handle))
                continue;
            double total = 0;
            var hasOne = false;
            var hasSix = false;
            foreach (var die in sampler.Buffer)
            {
                total += input.Points[die - 1]; // Preserve left-to-right double arithmetic, without epsilon.
                hasOne |= die == 1;
                hasSix |= die == 6;
            }
            var average = total / input.RollCount;
            if (
                average >= input.MinimumAverage
                && average <= input.MaximumAverage
                && total % 12 == 0
                && hasOne
                && hasSix
            )
                qualified.Add(new(handle, sampler.UniqueCount - 1));
        }

        // Draw one priority for EVERY qualifying key, in first-occurrence order, AFTER generation.
        // This also preserves consumption when callers intentionally supply the same Random twice.
        // Sorted bounded top ten is equivalent to stable OrderBy(random.Next()).Take(10), including ties.
        var selected = new SelectedSequence[10];
        var count = 0;
        foreach (var candidate in qualified)
        {
            var priority = select.Next();
            var insert = 0;
            while (insert < count && selected[insert].Priority <= priority)
                insert++;
            if (insert == 10)
                continue;
            if (count < 10)
                count++;
            for (var i = count - 1; i > insert; i--)
                selected[i] = selected[i - 1];
            selected[insert] = new(candidate, priority);
        }
        var rows = new List<WheelSimulationRow>(count);
        var cells = new object[10, 1];
        for (var i = 0; i < count; i++)
        {
            selected[i].Value.Sequence.CopyTo(sampler.Buffer, 12);
            var method = SequenceText.Format(sampler.Buffer);
            rows.Add(new(selected[i].Value.UniqueIndex, method));
            cells[i, 0] = method;
        }
        if (count < 10)
        {
            var empty = string.Join(",", Enumerable.Repeat("null", input.RollCount));
            for (var i = count; i < 10; i++)
                cells[i, 0] = empty; // Legacy writes literal "null,...", not blank cells.
        }
        return new(rows, cells, input.AttemptCount, sampler.UniqueCount, qualified.Count);
    }

    private readonly record struct QualifiedSequence(SequenceHandle Sequence, int UniqueIndex);

    private readonly record struct SelectedSequence(QualifiedSequence Value, int Priority);
}
