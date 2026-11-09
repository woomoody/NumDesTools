namespace NumDesTools.Core.Simulation;

/// <summary>Same attempts and first-occurrence order as the legacy generator, without trajectory tables.</summary>
public static class AliceSimulation
{
    public static AliceSimulationOutput Run(AliceSimulationInput input, Random random)
    {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentNullException.ThrowIfNull(random);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(input.RollCount);
        ArgumentOutOfRangeException.ThrowIfNegative(input.AttemptCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(input.GridLoops);
        if (input.Rewards.Count != 24)
            throw new ArgumentException("Exactly 24 board rewards are required.", nameof(input));
        var horizon = (long)input.GridLoops * 24;
        if (horizon > int.MaxValue || input.RollCount >= horizon)
            throw new ArgumentException(
                "The legacy zero-based maxRoll gift/steps index must fit the trajectory.",
                nameof(input)
            );
        foreach (var condition in input.ExactPositions)
            if (condition.RollNumber < 1 || condition.RollNumber > horizon)
                throw new ArgumentException(
                    "Strong constraint roll lies outside the legacy trajectory.",
                    nameof(input)
                );
        var sampler = new UniqueSequenceSampler(input.RollCount, 6);
        var exact = input.ExactPositions.OrderBy(condition => condition.RollNumber).ToArray();
        var lastNeeded = Math.Max(
            input.RollCount,
            exact.Length == 0 ? 0 : exact[^1].RollNumber - 1
        );
        var visits = new int[25];
        var rows = new List<AliceSimulationRow>();
        long evaluated = 0;
        for (var attempt = 0; attempt < input.AttemptCount; attempt++)
        {
            // Always draw every die, including duplicate/rejected attempts and a saturated space.
            if (!sampler.TryGenerate(random, out _))
                continue;
            var sequence = sampler.Buffer;
            Array.Clear(visits);
            var position = (int)sequence[0];
            var steps = position;
            var gift = input.Rewards[0]; // Legacy first gift is rank[0], NOT the first landing's rank.
            var exactIndex = 0;
            var matches = true;
            for (var landing = 0; landing <= lastNeeded; landing++)
            {
                evaluated++;
                if (landing != 0)
                {
                    var die = sequence[landing % input.RollCount];
                    position = (position + die) % 24;
                    if (position == 0)
                        position = 24;
                    // Legacy reads index maxRoll: maxRoll + 1 landings. Do not change to maxRoll - 1.
                    if (landing <= input.RollCount)
                    {
                        steps = unchecked(steps + die);
                        gift = unchecked(gift + input.Rewards[position - 1]);
                    }
                }
                if (landing < input.RollCount)
                    visits[position]++;
                while (exactIndex < exact.Length && exact[exactIndex].RollNumber == landing + 1)
                {
                    if (exact[exactIndex].Position != position)
                        matches = false;
                    exactIndex++;
                }
                if (!matches)
                    break;
            }
            if (!matches)
                continue;
            foreach (var condition in input.VisitCounts)
            {
                var count = condition.Position is >= 1 and <= 24 ? visits[condition.Position] : 0;
                if (count != condition.Count)
                {
                    matches = false;
                    break;
                }
            }
            if (matches && gift == input.TargetGift)
                rows.Add(new(sampler.UniqueCount - 1, SequenceText.Format(sequence), gift, steps));
        }
        return new(rows, input.AttemptCount, sampler.UniqueCount, evaluated);
    }
}
