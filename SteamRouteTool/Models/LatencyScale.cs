using System;

namespace SteamRouteTool.Models;

internal enum LatencyGrade
{
    Unknown,
    Good,
    Fair,
    Poor,
}

/// <summary>Turns a round trip time into the colour and length of its bar.</summary>
/// <param name="GoodMs">At or below this, latency is good.</param>
/// <param name="FairMs">At or below this, latency is fair. Anything higher is poor.</param>
internal sealed record LatencyScale(int GoodMs, int FairMs)
{
    /// <summary>Latency that fills the whole bar.</summary>
    private const double FullBarMs = 200;

    /// <summary>Keeps a sliver visible for very fast relays.</summary>
    private const double ShortestBar = 0.03;

    public LatencyGrade Grade(int? milliseconds) => milliseconds switch
    {
        null => LatencyGrade.Unknown,
        int ms when ms <= GoodMs => LatencyGrade.Good,
        int ms when ms <= FairMs => LatencyGrade.Fair,
        _ => LatencyGrade.Poor,
    };

    /// <summary>How much of the bar to fill, from 0 to 1.</summary>
    public double BarLength(int? milliseconds) =>
        milliseconds is int ms ? Math.Min(1, Math.Max(ShortestBar, ms / FullBarMs)) : 0;
}
