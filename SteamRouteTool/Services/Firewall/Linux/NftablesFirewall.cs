using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services.Firewall.Linux;

/// <summary>Blocks relays with nftables, the firewall built into Linux. Needs to run as root.</summary>
internal sealed class NftablesFirewall(ICommandRunner commands, BootRules bootRules) : IRouteFirewall
{
    public const string DisplayName = "nftables";

    public const string Hint = "In nftables, these are the rules in the table \"steamroutetool\".";

    private readonly object _gate = new();

    public string Name => DisplayName;

    public string RulesHint => Hint;

    public string? AccessProblem => null;

    public static NftablesFirewall Create()
    {
        var commands = new CommandRunner();
        return new NftablesFirewall(commands, new BootRules(commands));
    }

    public Task<FirewallState> ReadAsync() => RunAsync(() => { });

    public Task<FirewallState> ApplyAsync(IReadOnlyCollection<LocationBlock> blocks) => RunAsync(() =>
    {
        Dictionary<string, NftLocation> locations = Load();
        foreach (LocationBlock block in blocks)
        {
            if (block.Relays.Count == 0)
            {
                locations.Remove(block.LocationCode);
                continue;
            }

            locations[block.LocationCode] = new NftLocation(
                block.Relays.Select(relay => relay.Address).ToList(),
                PortRange.Merge(block.Relays.Select(relay => relay.Ports)));
        }

        Store(locations);
    });

    public Task<FirewallState> ClearAsync() => RunAsync(() => Store([]));

    private Dictionary<string, NftLocation> Load()
    {
        // Asking for a table that does not exist is an error, so look for it first.
        string table = $"table {NftRuleset.Family} {NftRuleset.TableName}";
        bool exists = Nft(["list", "tables"]).Split('\n').Any(line => line.Trim() == table);

        // -n keeps ports as numbers.
        return exists
            ? NftRuleset.Read(Nft(["-n", "list", "table", NftRuleset.Family, NftRuleset.TableName]))
            : new Dictionary<string, NftLocation>(StringComparer.OrdinalIgnoreCase);
    }

    private void Store(Dictionary<string, NftLocation> locations)
    {
        string script = NftRuleset.Write(locations);
        Nft(["-f", "-"], script);

        if (locations.Count == 0) bootRules.Remove();
        else bootRules.Save(script, FindNft());
    }

    private string Nft(IReadOnlyList<string> arguments, string input = "")
    {
        CommandResult result = commands.Run(FindNft(), arguments, input);
        if (result.ExitCode == 0) return result.Output;

        string reason = result.Error.Split('\n', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
        throw new FirewallException($"nftables reported: {reason.Trim()}");
    }

    private string FindNft() => commands.Find("nft")
        ?? throw new FirewallException("The \"nft\" command is missing. Install the nftables package and try again.");

    /// <summary>Runs an operation in the background, one at a time, and returns the result of it.</summary>
    private Task<FirewallState> RunAsync(Action operation) => Task.Run(() =>
    {
        lock (_gate)
        {
            operation();
            Dictionary<string, NftLocation> locations = Load();
            return FirewallState.From(locations.Select(entry => (entry.Key, entry.Value.Addresses.AsEnumerable()))) with
            {
                SurvivesRestart = locations.Count == 0 ? bootRules.IsSupported : bootRules.AreSaved,
            };
        }
    });
}
