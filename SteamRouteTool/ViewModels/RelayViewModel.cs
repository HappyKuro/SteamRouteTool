using System.Collections.Generic;
using System.Net;
using SteamRouteTool.Models;

namespace SteamRouteTool.ViewModels;

/// <summary>One relay under an expanded location.</summary>
internal sealed class RelayViewModel : RouteRowViewModel
{
    private bool _isBlocked;
    private bool _wasPinged;
    private int _pendingPings;
    private int? _latencyMs;

    public RelayViewModel(Relay relay, LocationViewModel location, LatencyScale scale)
        : base(scale)
    {
        Relay = relay;
        Location = location;
        Relays = [this];
    }

    public Relay Relay { get; }

    public LocationViewModel Location { get; }

    public override IReadOnlyList<RelayViewModel> Relays { get; }

    public IPAddress Address => Relay.Address;

    public override bool? IsBlocked
    {
        get => _isBlocked;
        set
        {
            if (value == _isBlocked) return;

            ShowBlocked(value == true);
            Location.RaiseEdited();
        }
    }

    public override string BlockLabel => _isBlocked ? "Blocked" : "";

    public override int? LatencyMs => _latencyMs;

    public override bool IsPinging => _pendingPings > 0;

    public override bool IsUnreachable => _wasPinged && _latencyMs is null;

    /// <summary>Whether a ping could fill in a missing latency.</summary>
    public bool NeedsPing => !_isBlocked && !_wasPinged && !IsPinging;

    public override string Description =>
        $"{Address}, {LatencyText}, {(_isBlocked ? "blocked" : "not blocked")}";

    public override string PingLabel => "Ping this relay";

    public override string CopyLabel => "Copy IP address";

    /// <summary>Shows a block state without treating it as an edit.</summary>
    public void ShowBlocked(bool isBlocked)
    {
        if (_isBlocked == isBlocked) return;

        _isBlocked = isBlocked;

        // A reply that was missing because of the block says nothing about the route.
        if (!isBlocked && _latencyMs is null) _wasPinged = false;

        RaiseBlockedChanged();
        Location.RaiseBlockedChanged();
    }

    /// <summary>Marks a ping as on its way. Every call needs a matching <see cref="EndPing"/>.</summary>
    public void BeginPing()
    {
        _pendingPings++;
        ShowLatency();
    }

    /// <summary>Ends a ping without a result, because it was cancelled or never sent.</summary>
    public void EndPing()
    {
        _pendingPings--;
        ShowLatency();
    }

    /// <summary>Records a ping's result. Null means there was no reply.</summary>
    public void SetLatency(int? milliseconds)
    {
        // Blocked while the ping was in flight: keep the last real reading.
        if (milliseconds is null && _isBlocked) return;

        _wasPinged = true;
        _latencyMs = milliseconds;
    }

    private void ShowLatency()
    {
        RaiseLatencyChanged();
        Location.RaiseLatencyChanged();
    }
}
