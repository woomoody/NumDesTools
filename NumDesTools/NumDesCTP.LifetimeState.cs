using System;
using System.Collections.Generic;

namespace NumDesTools;

/// <summary>Managed-only session/creation identity. No Excel, UI, configuration or shared-app ownership.</summary>
internal sealed class NumDesCtpLifetimeState
{
    internal sealed class Creation(bool wpf, string name, object generation)
    {
        internal readonly bool Wpf = wpf;
        internal readonly string Name = name;
        internal readonly object Generation = generation;
    }

    private readonly object _gate = new();
    private readonly Dictionary<(bool Wpf, string Name), Creation> _pending = new();
    private object _generation = new();
    private bool _active = true;

    internal object? Capture()
    {
        lock (_gate)
            return _active ? _generation : null;
    }

    internal void Initialize()
    {
        lock (_gate)
        {
            if (_active)
                return;
            _active = true;
            Invalidate();
        }
    }

    internal void Shutdown()
    {
        lock (_gate)
        {
            _active = false;
            Invalidate();
        }
    }

    internal void Invalidate()
    {
        lock (_gate)
        {
            _generation = new object();
            _pending.Clear();
        }
    }

    internal bool IsCurrent(object? generation)
    {
        lock (_gate)
            return _active && ReferenceEquals(generation, _generation);
    }

    internal Creation? BeginCreation(bool wpf, string name)
    {
        lock (_gate)
        {
            if (!_active || _pending.ContainsKey((wpf, name)))
                return null;
            var request = new Creation(wpf, name, _generation);
            _pending.Add((wpf, name), request);
            return request;
        }
    }

    internal bool IsCurrent(Creation? request)
    {
        lock (_gate)
            return request != null
                && IsCurrent(request.Generation)
                && _pending.TryGetValue((request.Wpf, request.Name), out var current)
                && ReferenceEquals(current, request);
    }

    internal void Complete(Creation? request)
    {
        lock (_gate)
            if (
                request != null
                && _pending.TryGetValue((request.Wpf, request.Name), out var current)
                && ReferenceEquals(current, request)
            )
                _pending.Remove((request.Wpf, request.Name));
    }

    internal void CancelCreation(bool wpf, string name)
    {
        lock (_gate)
            _pending.Remove((wpf, name));
    }
}
