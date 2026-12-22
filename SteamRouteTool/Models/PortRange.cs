using System;
using System.Collections.Generic;
using System.Linq;

namespace SteamRouteTool.Models;

/// <summary>An inclusive TCP/UDP port range, as advertised by a relay.</summary>
internal readonly record struct PortRange
{
    /// <summary>
    /// Used when a relay does not advertise a range. Wide enough to cover every range Valve
    /// currently publishes.
    /// </summary>
    public static readonly PortRange SteamDefault = new(27015, 27202);

    public PortRange(int low, int high)
    {
        if (!IsValid(low, high)) throw new ArgumentOutOfRangeException(nameof(high), $"{low}-{high} is not a port range.");

        Low = low;
        High = high;
    }

    public int Low { get; }

    public int High { get; }

    public static bool IsValid(int low, int high) => low >= 0 && low <= high && high <= 65535;

    public override string ToString() => Low == High ? $"{Low}" : $"{Low}-{High}";

    /// <summary>
    /// Formats ranges the way both firewalls write them: a comma separated list of ports and
    /// "low-high" ranges.
    /// </summary>
    public static string Format(IEnumerable<PortRange> ranges) => string.Join(",", Merge(ranges));

    /// <summary>Collapses overlapping and adjacent ranges into the smallest equivalent set.</summary>
    public static IReadOnlyList<PortRange> Merge(IEnumerable<PortRange> ranges)
    {
        var merged = new List<PortRange>();
        foreach (PortRange range in ranges.OrderBy(r => r.Low))
        {
            int last = merged.Count - 1;
            if (last < 0 || range.Low > merged[last].High + 1)
            {
                merged.Add(range);
            }
            else if (range.High > merged[last].High)
            {
                merged[last] = new PortRange(merged[last].Low, range.High);
            }
        }

        return merged;
    }
}
