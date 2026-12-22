using System;
using System.Collections.Generic;
using System.Linq;
using SteamRouteTool.Models;
using SteamRouteTool.Services.Firewall;
using static SteamRouteTool.ViewModels.Wording;

namespace SteamRouteTool.ViewModels;

/// <summary>A location row: the relays of one data centre taken together.</summary>
internal sealed class LocationViewModel : RouteRowViewModel
{
    private readonly RelayLocation _location;
    private readonly Action<LocationViewModel> _edited;
    private bool _isExpanded;

    /// <param name="edited">Called after the user blocks or unblocks any relay here.</param>
    public LocationViewModel(RelayLocation location, LatencyScale scale, Action<LocationViewModel> edited)
        : base(scale)
    {
        _location = location;
        _edited = edited;
        Relays = location.Relays.Select(relay => new RelayViewModel(relay, this, scale)).ToList();
        (City, Area) = SplitName(location.Name);
    }

    public string Code => _location.Code;

    public string Name => _location.Name;

    /// <summary>The name without the part in brackets, e.g. "Amsterdam".</summary>
    public string City { get; }

    /// <summary>The part in brackets, e.g. "Netherlands", or null when the name has none.</summary>
    public string? Area { get; }

    public string Detail => Area is null ? RelayCount : $"{Area} · {RelayCount}";

    public override IReadOnlyList<RelayViewModel> Relays { get; }

    /// <summary>A single relay has nothing more to show than its location already does.</summary>
    public bool CanExpand => Relays.Count > 1;

    public bool IsExpanded
    {
        get => _isExpanded;
        set => Set(ref _isExpanded, value && CanExpand);
    }

    public override bool? IsBlocked
    {
        get
        {
            int blocked = BlockedCount;
            return blocked == 0 ? false : blocked == Relays.Count ? true : null;
        }
        set
        {
            if (value == IsBlocked) return;

            ShowBlocked(value == true);
            RaiseEdited();
        }
    }

    public override string BlockLabel => IsBlocked switch
    {
        false => "",
        true => "Blocked",
        null => $"{BlockedCount} of {Relays.Count}",
    };

    /// <summary>The fastest relay here that is still open, or the fastest of all when none is.</summary>
    public override int? LatencyMs =>
        Relays.Where(relay => relay.IsBlocked == false).Min(relay => relay.LatencyMs)
        ?? Relays.Min(relay => relay.LatencyMs);

    public override bool IsPinging => Relays.Any(relay => relay.IsPinging);

    public override bool IsUnreachable => Relays.All(relay => relay.IsUnreachable);

    public override string Description => $"{Name}, {RelayCount}, {LatencyText}, " + IsBlocked switch
    {
        false => "not blocked",
        true => "blocked",
        null => $"{BlockedCount} of {Relays.Count} blocked",
    };

    public override string PingLabel => "Ping this location";

    public override string CopyLabel => Relays.Count == 1 ? "Copy IP address" : "Copy IP addresses";

    private int BlockedCount => Relays.Count(relay => relay.IsBlocked == true);

    private string RelayCount => Count(Relays.Count, "relay");

    /// <summary>Shows a block state for every relay here without treating it as an edit.</summary>
    public void ShowBlocked(bool isBlocked)
    {
        foreach (RelayViewModel relay in Relays) relay.ShowBlocked(isBlocked);
    }

    public void RaiseEdited() => _edited(this);

    /// <summary>The state to save to the firewall.</summary>
    public LocationBlock ToBlock() => new(
        Code,
        Relays.Where(relay => relay.IsBlocked == true).Select(relay => relay.Relay).ToList());

    /// <summary>Whether the name, Valve's code or any relay address contains the text.</summary>
    public bool Matches(string text)
    {
        return Contains(Name) || Contains(Code) || Relays.Any(relay => Contains(relay.Address.ToString()));

        bool Contains(string value) => value.IndexOf(text, StringComparison.CurrentCultureIgnoreCase) >= 0;
    }

    private static (string City, string? Area) SplitName(string name)
    {
        int bracket = name.LastIndexOf(" (", StringComparison.Ordinal);
        return bracket > 0 && name.EndsWith(")", StringComparison.Ordinal)
            ? (name.Substring(0, bracket), name.Substring(bracket + 2, name.Length - bracket - 3))
            : (name, null);
    }
}
