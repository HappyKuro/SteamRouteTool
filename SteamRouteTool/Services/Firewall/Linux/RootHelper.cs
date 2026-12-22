using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading.Tasks;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services.Firewall.Linux;

/// <summary>
/// The part that runs as root on Linux. The window starts it through pkexec and then sends it one
/// request per line on its standard input. It answers each with one line, and ends when the window
/// closes. Requests are plain data: what they turn into is decided here, not by the sender.
/// </summary>
internal static class RootHelper
{
    /// <summary>Command line argument that starts the program as the helper, without a window.</summary>
    public const string Argument = "--firewall-helper";

    public static async Task RunAsync(TextReader requests, TextWriter replies, IRouteFirewall firewall)
    {
        while (await requests.ReadLineAsync() is string line)
        {
            HelperReply reply;
            try
            {
                FirewallState state = await HandleAsync(line, firewall);
                reply = new HelperReply
                {
                    Blocked = state.Blocked.ToDictionary(
                        entry => entry.Key,
                        entry => entry.Value.Select(address => address.ToString()).ToArray()),
                    SurvivesRestart = state.SurvivesRestart,
                };
            }
            catch (Exception ex)
            {
                // Whatever it is, the window should hear about it and be able to go on.
                reply = new HelperReply { Error = ex.Message };
            }

            await replies.WriteLineAsync(JsonSerializer.Serialize(reply, HelperJson.Default.HelperReply));
            await replies.FlushAsync();
        }
    }

    private static Task<FirewallState> HandleAsync(string line, IRouteFirewall firewall)
    {
        HelperRequest request = JsonSerializer.Deserialize(line, HelperJson.Default.HelperRequest)
            ?? throw new FormatException("The request is empty.");

        return request.Action switch
        {
            HelperAction.Read => firewall.ReadAsync(),
            HelperAction.Apply => firewall.ApplyAsync(request.Locations.Select(location => location.ToBlock()).ToList()),
            HelperAction.Clear => firewall.ClearAsync(),
            _ => throw new FormatException("The request is unknown."),
        };
    }
}

internal enum HelperAction
{
    Read,
    Apply,
    Clear,
}

internal sealed record HelperRequest(HelperAction Action)
{
    public HelperLocation[] Locations { get; init; } = [];
}

internal sealed record HelperLocation(string Code, HelperRelay[] Relays)
{
    public static HelperLocation From(LocationBlock block) => new(
        block.LocationCode,
        block.Relays
            .Select(relay => new HelperRelay(relay.Address.ToString(), relay.Ports.Low, relay.Ports.High))
            .ToArray());

    /// <summary>Converting to real addresses and port ranges fails for anything that is not one.</summary>
    public LocationBlock ToBlock() => new(
        Code,
        Relays.Select(relay => new Relay(IPAddress.Parse(relay.Address), new PortRange(relay.Low, relay.High))).ToList());
}

internal sealed record HelperRelay(string Address, int Low, int High);

internal sealed record HelperReply
{
    /// <summary>What went wrong, or null when the rest of the reply is valid.</summary>
    public string? Error { get; init; }

    public Dictionary<string, string[]> Blocked { get; init; } = [];

    public bool SurvivesRestart { get; init; }

    public FirewallState ToState() =>
        FirewallState.From(Blocked.Select(entry => (entry.Key, entry.Value.Select(IPAddress.Parse)))) with
        {
            SurvivesRestart = SurvivesRestart,
        };
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase, UseStringEnumConverter = true)]
[JsonSerializable(typeof(HelperRequest))]
[JsonSerializable(typeof(HelperReply))]
internal sealed partial class HelperJson : JsonSerializerContext;
