namespace NumDesTools.Core.Simulation;

// Fixed-length base-N encodings are injective. Overflow uses exact byte equality, never hashes as identity.
internal sealed class UniqueSequenceSampler
{
    private readonly int _faces;
    private readonly HashSet<ulong>? _packed;
    private readonly HashSet<byte[]>? _wide;
    internal byte[] Buffer { get; }
    internal int UniqueCount { get; private set; }

    internal UniqueSequenceSampler(int rolls, int faces)
    {
        _faces = faces;
        Buffer = new byte[rolls];
        ulong maximum = 0;
        var fits = true;
        for (var i = 0; i < rolls; i++)
        {
            if (maximum > (ulong.MaxValue - (ulong)(faces - 1)) / (ulong)faces)
            {
                fits = false;
                break;
            }
            maximum = maximum * (ulong)faces + (ulong)(faces - 1);
        }
        if (fits)
            _packed = new HashSet<ulong>();
        else
            _wide = new HashSet<byte[]>(ByteSequenceComparer.Instance);
    }

    internal bool TryGenerate(Random random, out SequenceHandle handle)
    {
        ulong key = 0;
        for (var i = 0; i < Buffer.Length; i++)
        {
            var value = random.Next(1, _faces + 1);
            Buffer[i] = (byte)value;
            if (_packed != null)
                key = key * (ulong)_faces + (ulong)(value - 1);
        }
        if (_packed != null)
        {
            handle = new(key, null);
            if (!_packed.Add(key))
                return false;
        }
        else
        {
            if (_wide!.Contains(Buffer))
            {
                handle = default;
                return false;
            }
            var retained = (byte[])Buffer.Clone();
            _wide.Add(retained);
            handle = new(0, retained);
        }
        UniqueCount++;
        return true;
    }

    private sealed class ByteSequenceComparer : IEqualityComparer<byte[]>
    {
        internal static readonly ByteSequenceComparer Instance = new();

        public bool Equals(byte[]? x, byte[]? y) =>
            ReferenceEquals(x, y) || (x != null && y != null && x.AsSpan().SequenceEqual(y));

        public int GetHashCode(byte[] value)
        {
            uint hash = 2166136261;
            foreach (var item in value)
                hash = unchecked((hash ^ item) * 16777619);
            return unchecked((int)hash);
        }
    }
}

internal readonly record struct SequenceHandle(ulong Packed, byte[]? Bytes)
{
    internal void CopyTo(byte[] target, int faces)
    {
        if (Bytes != null)
        {
            Bytes.CopyTo(target, 0);
            return;
        }
        var key = Packed;
        for (var i = target.Length - 1; i >= 0; i--)
        {
            target[i] = (byte)(key % (ulong)faces + 1);
            key /= (ulong)faces;
        }
    }
}

internal static class SequenceText
{
    internal static string Format(byte[] sequence)
    {
        var length = sequence.Length * 2 - 1;
        foreach (var item in sequence)
            if (item >= 10)
                length++;
        return string.Create(
            length,
            sequence,
            static (text, values) =>
            {
                var offset = 0;
                for (var i = 0; i < values.Length; i++)
                {
                    if (i != 0)
                        text[offset++] = ',';
                    var value = values[i];
                    if (value >= 10)
                        text[offset++] = (char)('0' + value / 10);
                    text[offset++] = (char)('0' + value % 10);
                }
            }
        );
    }
}
