using System;
using System.Collections.Generic;

namespace NumDesTools;

/// <summary>Excel-thread reservation across a reentrant Child setter, before Tag publication.</summary>
internal sealed class NumDesCtpContentReservations
{
    private readonly HashSet<object> _reserved = new(ReferenceEqualityComparer.Instance);

    internal bool IsReserved(object content) => content != null && _reserved.Contains(content);

    internal IDisposable Reserve(object content)
    {
        if (!_reserved.Add(content))
            throw new InvalidOperationException("CTP content adoption is already in progress.");
        return new Reservation(this, content);
    }

    private sealed class Reservation(NumDesCtpContentReservations owner, object content)
        : IDisposable
    {
        private NumDesCtpContentReservations? _owner = owner;
        private object? _content = content;

        public void Dispose()
        {
            var owner = _owner;
            var content = _content;
            _owner = null;
            _content = null;
            if (owner != null)
                owner._reserved.Remove(content);
        }
    }
}
