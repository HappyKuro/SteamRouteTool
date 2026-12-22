using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services.Firewall.Windows;

/// <summary>
/// Translates blocked relays into Windows Firewall rules and back. Each location gets one rule
/// per protocol, named <c>SteamRouteTool-{protocol}-{location}</c>.
/// </summary>
/// <param name="openStore">Opens the rule store. Called once per operation.</param>
internal sealed class WindowsFirewall(Func<IFirewallRuleStore> openStore, bool isAdministrator) : IRouteFirewall
{
    /// <summary>Starts the name of every rule this tool owns, which is how it finds them again.</summary>
    private const string RulePrefix = "SteamRouteTool-";

    /// <summary>Rules left by the older TF2RoutingTool.</summary>
    private const string LegacyRulePrefix = "TF2RoutingTool-";

    private static readonly RuleProtocol[] Protocols = [RuleProtocol.Udp, RuleProtocol.Tcp, RuleProtocol.Icmp];

    private readonly object _gate = new();
    private bool _isLegacyCleanupDone;

    public string Name => "Windows Firewall";

    public string RulesHint => "In Windows Firewall, these are the outbound rules whose names start with SteamRouteTool.";

    public string? AccessProblem => isAdministrator
        ? null
        : "You can compare routes, but blocking them needs administrator rights. "
          + "Close the tool and start it with \"Run as administrator\".";

    public Task<FirewallState> ReadAsync() => RunAsync(store =>
    {
        if (!_isLegacyCleanupDone) RemoveLegacyRules(store);
        _isLegacyCleanupDone = true;
    });

    public Task<FirewallState> ApplyAsync(IReadOnlyCollection<LocationBlock> blocks) => RunAsync(store =>
    {
        foreach (LocationBlock block in blocks)
        {
            foreach (string name in RuleNames(block.LocationCode)) store.RemoveAll(name);
            if (block.Relays.Count == 0) continue;

            List<IPAddress> addresses = block.Relays.Select(relay => relay.Address).ToList();
            string ports = PortRange.Format(block.Relays.Select(relay => relay.Ports));

            foreach (RuleProtocol protocol in Protocols)
            {
                store.Add(new BlockRule(
                    RuleName(protocol, block.LocationCode),
                    protocol,
                    addresses,
                    protocol == RuleProtocol.Icmp ? null : ports,
                    $"Blocks outbound traffic to the \"{block.LocationCode}\" Steam relays. Created by SteamRouteTool."));
            }
        }
    });

    public Task<FirewallState> ClearAsync() => RunAsync(store => RemoveByPrefix(store, RulePrefix));

    private static FirewallState Read(IFirewallRuleStore store) =>
        FirewallState.From(store.Find(RulePrefix).Where(IsInEffect).Select(rule => (LocationOf(rule), rule.RemoteAddresses.AsEnumerable())))
        with
        {
            IsFirewallOn = store.IsFirewallOn,
        };

    /// <summary>
    /// Games talk to relays over UDP, so the UDP rule alone decides whether a relay counts as
    /// blocked.
    /// </summary>
    private static bool IsInEffect(StoredRule rule) => rule.IsBlocking && rule.Protocol == RuleProtocol.Udp;

    private static string LocationOf(StoredRule udpRule)
    {
        string prefix = RuleName(RuleProtocol.Udp, "");
        return udpRule.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
            ? udpRule.Name[prefix.Length..]
            : udpRule.Name[RulePrefix.Length..];
    }

    private static string RuleName(RuleProtocol protocol, string locationCode) =>
        $"{RulePrefix}{protocol.ToString().ToUpperInvariant()}-{locationCode}";

    /// <summary>
    /// Every name a location's rules can have. Releases before 1.0.3 wrote a single UDP rule
    /// without a protocol in its name.
    /// </summary>
    private static IEnumerable<string> RuleNames(string locationCode) =>
        Protocols.Select(protocol => RuleName(protocol, locationCode)).Append(RulePrefix + locationCode);

    private static void RemoveLegacyRules(IFirewallRuleStore store)
    {
        try
        {
            RemoveByPrefix(store, LegacyRulePrefix);
        }
        catch (FirewallException ex)
        {
            // Nothing depends on this, so it must not keep the current rules from being read.
            Trace.WriteLine("Skipped cleaning up after TF2RoutingTool: " + ex.Message);
        }
    }

    private static void RemoveByPrefix(IFirewallRuleStore store, string prefix)
    {
        IEnumerable<string> names = store.Find(prefix).Select(rule => rule.Name);
        foreach (string name in names.Distinct(StringComparer.OrdinalIgnoreCase)) store.RemoveAll(name);
    }

    /// <summary>
    /// Runs an operation in the background, because COM calls are too slow for the UI thread, and
    /// one at a time, because each of them rewrites rules in several steps.
    /// </summary>
    private Task<FirewallState> RunAsync(Action<IFirewallRuleStore> operation) => Task.Run(() =>
    {
        lock (_gate)
        {
            IFirewallRuleStore store = openStore();
            operation(store);
            return Read(store);
        }
    });
}
