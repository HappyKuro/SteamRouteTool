using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services.Firewall.Linux;

/// <summary>The relays blocked at one location.</summary>
internal sealed record NftLocation(IReadOnlyCollection<IPAddress> Addresses, IReadOnlyCollection<PortRange> Ports);

/// <summary>
/// Writes and reads the tool's nftables table. Nothing else uses that table, so other firewalls on
/// the computer (ufw, firewalld, Docker) are not affected by it, and cannot overrule it either.
/// </summary>
internal static partial class NftRuleset
{
    public const string Family = "inet";
    public const string TableName = "steamroutetool";

    /// <summary>
    /// Writes a script for <c>nft -f</c> that makes the table block exactly these locations. nft
    /// runs a script as one step, so there is no moment without rules, and an error changes nothing.
    /// </summary>
    public static string Write(IReadOnlyDictionary<string, NftLocation> locations)
    {
        var script = new StringBuilder();
        script.Append("# Created by SteamRouteTool.\n");

        // Adding the table first keeps the delete from failing when there is none yet.
        script.Append($"add table {Family} {TableName}\n");
        script.Append($"delete table {Family} {TableName}\n");
        if (locations.Count == 0) return script.ToString();

        List<KeyValuePair<string, NftLocation>> sorted = locations.OrderBy(entry => entry.Key, StringComparer.Ordinal).ToList();
        script.Append($"table {Family} {TableName} {{\n");
        foreach ((string code, NftLocation location) in sorted)
        {
            Check(code, location);
            script.Append($"\tset relays_{code} {{\n\t\ttype ipv4_addr\n");
            script.Append($"\t\telements = {{ {string.Join(", ", location.Addresses)} }}\n\t}}\n");
            script.Append($"\tset ports_{code} {{\n\t\ttype inet_service\n\t\tflags interval\n");
            script.Append($"\t\telements = {{ {string.Join(", ", PortRange.Merge(location.Ports))} }}\n\t}}\n");
        }

        script.Append("\tchain output {\n\t\ttype filter hook output priority 0; policy accept;\n");
        foreach ((string code, _) in sorted)
        {
            script.Append($"\t\tip daddr @relays_{code} udp dport @ports_{code} drop\n");
            script.Append($"\t\tip daddr @relays_{code} tcp dport @ports_{code} drop\n");
            script.Append($"\t\tip daddr @relays_{code} ip protocol icmp drop\n");
        }

        script.Append("\t}\n}\n");
        return script.ToString();
    }

    /// <summary>Reads the locations back from what <c>nft list table</c> prints.</summary>
    public static Dictionary<string, NftLocation> Read(string listing)
    {
        ILookup<(string Kind, string Code), string> elements = SetPattern().Matches(listing).ToLookup(
            set => (set.Groups["kind"].Value, set.Groups["code"].Value),
            set => set.Groups["elements"].Value);

        var locations = new Dictionary<string, NftLocation>(StringComparer.OrdinalIgnoreCase);
        foreach ((_, string code) in elements.Select(set => set.Key).Where(key => key.Kind == "relays"))
        {
            List<IPAddress> addresses = Split(elements[("relays", code)])
                .Select(text => IPAddress.TryParse(text, out IPAddress? address) ? address : null)
                .OfType<IPAddress>()
                .ToList();
            List<PortRange> ports = Split(elements[("ports", code)]).Select(ReadPorts).OfType<PortRange>().ToList();

            // Someone may have edited the table by hand. Never let that get in the way of later changes.
            if (ports.Count == 0) ports.Add(PortRange.SteamDefault);
            if (addresses.Count > 0) locations[code] = new NftLocation(addresses, ports);
        }

        return locations;

        static IEnumerable<string> Split(IEnumerable<string> lists) =>
            lists.SelectMany(list => list.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries));
    }

    private static PortRange? ReadPorts(string text)
    {
        string[] ends = text.Split('-');
        return int.TryParse(ends[0], out int low) && int.TryParse(ends[^1], out int high) && PortRange.IsValid(low, high)
            ? new PortRange(low, high)
            : null;
    }

    /// <summary>
    /// The script runs as root, so nothing but plain names and numbers may end up in it. Addresses
    /// and ports are typed and cannot be anything else.
    /// </summary>
    private static void Check(string code, NftLocation location)
    {
        if (!CodePattern().IsMatch(code)) throw new FirewallException($"\"{code}\" is not a location code.");
        if (location.Addresses.Count == 0 || location.Ports.Count == 0)
        {
            throw new FirewallException($"There is nothing to block for \"{code}\".");
        }
    }

    [GeneratedRegex(@"^[A-Za-z0-9_]{1,64}\z", RegexOptions.CultureInvariant)]
    private static partial Regex CodePattern();

    [GeneratedRegex(
        @"\bset (?<kind>relays|ports)_(?<code>\w+) \{[^{}]*\belements = \{(?<elements>[^{}]*)\}",
        RegexOptions.CultureInvariant)]
    private static partial Regex SetPattern();
}
