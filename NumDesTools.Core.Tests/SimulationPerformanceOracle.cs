using System.Text;

namespace NumDesTools.Core.Tests;

// Frozen managed transcription of ArrayConv.UniqueRandomMethod / RandChooseDataFormDictionary
// and PubMetToExcelFunc.cs:626-791,1198-1319. Only ExcelEmpty/COM conversion is outside this oracle.
internal static class SimulationPerformanceOracle
{
    internal sealed record Exact(int RollNumber, int Position);

    internal sealed record Visits(int Position, int Count);

    internal sealed record AliceRow(int UniqueIndex, string Method, int Gift, int Steps);

    internal sealed record AliceResult(List<AliceRow> Rows, int UniqueCount);

    internal sealed record WheelResult(
        Dictionary<int, List<int>> Rows,
        int UniqueCount,
        int QualifiedCount
    );

    internal static List<List<int>> Unique(int rolls, int attempts, int faces, Random random)
    {
        var result = new List<List<int>>();
        var seen = new HashSet<string>();
        for (var i = 0; i < attempts; i++)
        {
            var scheme = new List<int>();
            for (var j = 0; j < rolls; j++)
                scheme.Add(random.Next(1, faces + 1));
            if (seen.Add(string.Join(",", scheme)))
                result.Add(scheme);
        }
        return result;
    }

    internal static AliceResult Alice(
        int rolls,
        int attempts,
        int loops,
        int[] rewards,
        Exact[] exact,
        Visits[] visits,
        int targetGift,
        Random random
    )
    {
        var permutations = Unique(rolls, attempts, 6, random);
        var positions = new Dictionary<int, List<int>>();
        var steps = new Dictionary<int, List<int>>();
        var gifts = new Dictionary<int, List<int>>();
        for (var i = 0; i < permutations.Count; i++)
        {
            var p = new List<int>();
            var s = new List<int>();
            var g = new List<int>();
            for (var j = 0; j < loops * 24; j++)
            {
                var mod = (j + 1) % rolls;
                if (mod == 0)
                    mod = rolls;
                if (j == 0)
                {
                    p.Add(permutations[i][0]);
                    s.Add(permutations[i][0]);
                    g.Add(rewards[0]); // Intentionally NOT rewards[first landing - 1].
                }
                else
                {
                    var pos = p[j - 1] + permutations[i][mod - 1];
                    s.Add(unchecked(s[j - 1] + permutations[i][mod - 1]));
                    pos %= 24;
                    if (pos == 0)
                        pos = 24;
                    p.Add(pos);
                    g.Add(unchecked(g[j - 1] + rewards[pos - 1]));
                }
            }
            positions[i] = p;
            steps[i] = s;
            gifts[i] = g;
        }
        var filtered = positions;
        foreach (var condition in exact)
            filtered = filtered
                .Where(pair => pair.Value[condition.RollNumber - 1] == condition.Position)
                .ToDictionary(pair => pair.Key, pair => pair.Value);
        foreach (var condition in visits)
            filtered = filtered
                .Where(pair =>
                    pair.Value.Take(rolls).Count(x => x == condition.Position) == condition.Count
                )
                .ToDictionary(pair => pair.Key, pair => pair.Value);
        var giftFilter = new Dictionary<int, int>();
        foreach (var key in filtered.Keys)
            giftFilter[key] = gifts[key][rolls]; // Zero-based rolls: rolls + 1 landings.
        var rows = new List<AliceRow>();
        foreach (var pair in giftFilter.Where(pair => pair.Value == targetGift).ToList())
        {
            var method = "";
            foreach (var die in permutations[pair.Key])
                method += die + ",";
            method = method.Substring(0, method.Length - 1);
            rows.Add(new AliceRow(pair.Key, method, pair.Value, steps[pair.Key][rolls]));
        }
        return new AliceResult(rows, permutations.Count);
    }

    internal static WheelResult Wheel(
        int rolls,
        int attempts,
        double[] points,
        double minimum,
        double maximum,
        Random generate,
        Random select
    )
    {
        var permutations = Unique(rolls, attempts, 12, generate);
        // Preserve the original dictionary lookup/conversion-shaped work, including temporary copies.
        var pointDictionary = points
            .Select((value, index) => (value, index))
            .ToDictionary(x => x.index + 1, x => new List<object> { 0, x.value, 0 });
        var qualified = new Dictionary<int, List<int>>();
        for (var i = 0; i < permutations.Count; i++)
        {
            var sequence = permutations[i];
            var values = new List<int>();
            double total = 0;
            for (var j = 0; j < sequence.Count; j++)
            {
                total += Convert.ToDouble(pointDictionary[sequence[j]][1]);
                values.Add(sequence[j]);
            }
            var average = total / sequence.Count;
            if (average >= minimum && average <= maximum && total % 12 == 0)
                qualified[i] = values;
        }
        qualified = qualified
            .Where(pair => pair.Value.Count(x => x == 1) >= 1)
            .ToDictionary(pair => pair.Key, pair => pair.Value);
        qualified = qualified
            .Where(pair => pair.Value.Count(x => x == 6) >= 1)
            .ToDictionary(pair => pair.Key, pair => pair.Value);
        var keys = qualified.Keys.ToList();
        var selected = keys.OrderBy(_ => select.Next()).Take(Math.Min(10, keys.Count)).ToList();
        return new WheelResult(
            selected.ToDictionary(key => key, key => qualified[key]),
            permutations.Count,
            qualified.Count
        );
    }

    internal static object[,] WheelCells(WheelResult result, int rolls)
    {
        var array = new object[10, rolls];
        var row = 0;
        foreach (var pair in result.Rows)
        {
            for (var column = 0; column < Math.Min(pair.Value.Count, rolls); column++)
                array[row, column] = pair.Value[column];
            row++;
        }
        var output = new object[10, 1];
        for (row = 0; row < 10; row++)
        {
            var values = new List<string>();
            for (var column = 0; column < rolls; column++)
                values.Add(array[row, column]?.ToString() ?? "null");
            output[row, 0] = string.Join(",", values);
        }
        return output;
    }

    internal static byte[] AliceBytes(IEnumerable<AliceRow> rows)
    {
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream, Encoding.UTF8);
        foreach (var row in rows)
        {
            writer.Write(row.UniqueIndex);
            writer.Write(row.Method);
            writer.Write(row.Gift);
            writer.Write(row.Steps);
        }
        return stream.ToArray();
    }

    internal static byte[] CellsBytes(object[,] cells)
    {
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream, Encoding.UTF8);
        writer.Write(cells.GetLength(0));
        writer.Write(cells.GetLength(1));
        foreach (var cell in cells)
            writer.Write((string)cell);
        return stream.ToArray();
    }
}

internal sealed class SimulationPerformanceRandom : Random
{
    private readonly Random _inner;
    private readonly int[]? _dice;
    private readonly int[]? _priorities;
    internal int DiceCalls { get; private set; }
    internal int PriorityCalls { get; private set; }

    internal SimulationPerformanceRandom(int seed) => _inner = new Random(seed);

    internal SimulationPerformanceRandom(int[] dice, int[]? priorities = null)
    {
        _inner = new Random(0);
        _dice = dice;
        _priorities = priorities;
    }

    public override int Next(int minValue, int maxValue)
    {
        var value = _dice == null ? _inner.Next(minValue, maxValue) : _dice[DiceCalls];
        DiceCalls++;
        if (value < minValue || value >= maxValue)
            throw new InvalidOperationException(
                "Scripted die is outside the requested random interval."
            );
        return value;
    }

    public override int Next()
    {
        var value = _priorities == null ? _inner.Next() : _priorities[PriorityCalls];
        PriorityCalls++;
        return value;
    }
}
