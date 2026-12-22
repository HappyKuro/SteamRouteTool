using System;
using System.Collections.Generic;
using System.Net;

namespace SteamRouteTool.Services.Firewall.Windows;

/// <summary>IP protocol numbers, as firewall rules use them.</summary>
internal enum RuleProtocol
{
    Icmp = 1,
    Tcp = 6,
    Udp = 17,
}

/// <summary>A rule that blocks outbound traffic to certain addresses.</summary>
internal sealed class BlockRule
{
    /// <param name="remotePorts">Ports to block, or null for all of them. ICMP has no ports.</param>
    public BlockRule(
        string name,
        RuleProtocol protocol,
        IReadOnlyCollection<IPAddress> remoteAddresses,
        string? remotePorts,
        string description)
    {
        // Windows reads a rule without addresses as "every address", so saving one would cut
        // the whole computer off from the network.
        if (remoteAddresses.Count == 0)
        {
            throw new ArgumentException("A block rule needs at least one address.", nameof(remoteAddresses));
        }

        Name = name;
        Protocol = protocol;
        RemoteAddresses = remoteAddresses;
        RemotePorts = remotePorts;
        Description = description;
    }

    public string Name { get; }

    public RuleProtocol Protocol { get; }

    public IReadOnlyCollection<IPAddress> RemoteAddresses { get; }

    public string? RemotePorts { get; }

    public string Description { get; }
}

/// <summary>A rule read back from Windows Firewall.</summary>
/// <param name="IsBlocking">False when the rule is switched off or does something other than block outbound traffic.</param>
internal sealed record StoredRule(
    string Name,
    RuleProtocol Protocol,
    IReadOnlyCollection<IPAddress> RemoteAddresses,
    bool IsBlocking);

/// <summary>Access to the rules in Windows Firewall. Every member throws <see cref="FirewallException"/> on failure.</summary>
internal interface IFirewallRuleStore
{
    /// <summary>Whether the firewall is on for the networks in use right now.</summary>
    bool IsFirewallOn { get; }

    /// <summary>Lists the rules whose name starts with <paramref name="namePrefix"/>.</summary>
    IReadOnlyList<StoredRule> Find(string namePrefix);

    void Add(BlockRule rule);

    /// <summary>
    /// Removes every rule called <paramref name="name"/>. There can be several, because names are
    /// not unique in Windows Firewall.
    /// </summary>
    void RemoveAll(string name);
}
