using System;
using System.Collections.Generic;
using System.Net;
using System.Threading.Tasks;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services.Firewall;

/// <summary>Raised when the firewall cannot be read or changed. The message is meant for the user.</summary>
internal sealed class FirewallException(string message, Exception? inner = null) : Exception(message, inner)
{
    /// <summary>The tool was not allowed to touch the firewall, so nothing was changed.</summary>
    public bool IsAccessDenied { get; init; }
}

/// <summary>The relays to block at one location. An empty list unblocks it.</summary>
internal sealed record LocationBlock(string LocationCode, IReadOnlyCollection<Relay> Relays);

/// <summary>What the firewall is doing for this tool right now.</summary>
/// <param name="Blocked">Blocked relay addresses by location code, whatever the case of the code.</param>
internal sealed record FirewallState(IReadOnlyDictionary<string, IReadOnlyCollection<IPAddress>> Blocked)
{
    public static readonly FirewallState NothingBlocked = From([]);

    /// <summary>When the firewall is off, blocked relays can still be reached.</summary>
    public bool IsFirewallOn { get; init; } = true;

    /// <summary>Whether blocks are still there after restarting the computer.</summary>
    public bool SurvivesRestart { get; init; } = true;

    /// <summary>Collects addresses by location. The same location may appear more than once.</summary>
    public static FirewallState From(IEnumerable<(string LocationCode, IEnumerable<IPAddress> Addresses)> entries)
    {
        var blocked = new Dictionary<string, IReadOnlyCollection<IPAddress>>(StringComparer.OrdinalIgnoreCase);
        foreach ((string code, IEnumerable<IPAddress> addresses) in entries)
        {
            var all = new HashSet<IPAddress>(addresses);
            if (blocked.TryGetValue(code, out IReadOnlyCollection<IPAddress>? known)) all.UnionWith(known);
            if (all.Count > 0) blocked[code] = all;
        }

        return new FirewallState(blocked);
    }
}

/// <summary>
/// Blocks relays with the operating system's firewall. Every method returns what the firewall
/// holds afterwards, and throws <see cref="FirewallException"/> when it cannot do its work.
/// </summary>
internal interface IRouteFirewall
{
    /// <summary>What users know the firewall as.</summary>
    string Name { get; }

    /// <summary>Where the rules can be found outside this tool.</summary>
    string RulesHint { get; }

    /// <summary>Why blocking is not going to work, or null when nothing is in the way.</summary>
    string? AccessProblem { get; }

    Task<FirewallState> ReadAsync();

    /// <summary>Makes each listed location block exactly the given relays. Others stay as they are.</summary>
    Task<FirewallState> ApplyAsync(IReadOnlyCollection<LocationBlock> blocks);

    /// <summary>Removes everything this tool created, for any game.</summary>
    Task<FirewallState> ClearAsync();
}
