using System.Collections.Generic;
using SteamRouteTool.Models;

namespace SteamRouteTool.ViewModels;

/// <summary>What location and relay rows have in common: a name, a latency and a block switch.</summary>
internal abstract class RouteRowViewModel(LatencyScale scale) : ObservableObject
{
    /// <summary>The relays this row stands for.</summary>
    public abstract IReadOnlyList<RelayViewModel> Relays { get; }

    /// <summary>
    /// Whether the row's relays are blocked, or null when only some are. Setting it counts as
    /// an edit by the user, which is saved to the firewall.
    /// </summary>
    public abstract bool? IsBlocked { get; set; }

    public bool IsFullyBlocked => IsBlocked == true;

    /// <summary>The state in words, shown next to the switch. Empty when nothing is blocked.</summary>
    public abstract string BlockLabel { get; }

    /// <summary>Best round trip in milliseconds, or null without a reading.</summary>
    public abstract int? LatencyMs { get; }

    /// <summary>Whether a reply is still outstanding.</summary>
    public abstract bool IsPinging { get; }

    /// <summary>Whether everything was pinged and nothing answered.</summary>
    public abstract bool IsUnreachable { get; }

    /// <summary>The row in words, for screen readers.</summary>
    public abstract string Description { get; }

    public abstract string PingLabel { get; }

    public abstract string CopyLabel { get; }

    public LatencyGrade Grade => scale.Grade(LatencyMs);

    public double BarLength => scale.BarLength(LatencyMs);

    /// <summary>The reading is about to be replaced, or from before the row was blocked.</summary>
    public bool IsLatencyOld => IsPinging || IsFullyBlocked;

    public string LatencyText
    {
        get
        {
            if (LatencyMs is int milliseconds) return $"{milliseconds} ms";
            if (IsPinging) return "…";

            // A blocked relay cannot answer, so its silence says nothing about the route.
            return IsUnreachable && IsBlocked == false ? "no reply" : "—";
        }
    }

    /// <summary>What <see cref="ToggleBlocked"/> would do.</summary>
    public string ToggleLabel => IsBlocked == false ? "Block" : "Unblock";

    /// <summary>Blocks the row, or unblocks it when any of it is blocked.</summary>
    public void ToggleBlocked() => IsBlocked = IsBlocked == false;

    public void RaiseLatencyChanged() => Raise(
        nameof(LatencyMs),
        nameof(LatencyText),
        nameof(Grade),
        nameof(BarLength),
        nameof(IsPinging),
        nameof(IsLatencyOld),
        nameof(IsUnreachable),
        nameof(Description));

    public void RaiseBlockedChanged()
    {
        Raise(nameof(IsBlocked), nameof(IsFullyBlocked), nameof(BlockLabel), nameof(ToggleLabel));

        // Blocking also decides which relays count towards the latency.
        RaiseLatencyChanged();
    }
}
