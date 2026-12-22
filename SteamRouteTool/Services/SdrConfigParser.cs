using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Sockets;
using System.Text.Json;
using System.Text.Json.Serialization;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services;

/// <summary>Reads the JSON that Steam's GetSDRConfig endpoint returns.</summary>
internal static class SdrConfigParser
{
    /// <exception cref="SdrConfigException">The response is not a relay list, or an empty one.</exception>
    public static IReadOnlyList<RelayLocation> Parse(byte[] json)
    {
        List<RelayLocation> locations = (Read(json).Pops ?? [])
            .Select(pop => ReadLocation(pop.Key, pop.Value))
            .OfType<RelayLocation>()
            .ToList();

        return locations.Count > 0
            ? locations
            : throw new SdrConfigException("Steam lists no relays for this app.");
    }

    /// <summary>The reason Steam gives in an error response, or null when it gives none.</summary>
    public static string? TryReadError(byte[] json)
    {
        try
        {
            string? message = Read(json).Message;
            return string.IsNullOrWhiteSpace(message) ? null : message;
        }
        catch (SdrConfigException)
        {
            return null;
        }
    }

    private static SdrConfig Read(byte[] json)
    {
        try
        {
            return JsonSerializer.Deserialize(json, SdrConfigJson.Default.SdrConfig) ?? new SdrConfig();
        }
        catch (JsonException ex)
        {
            throw new SdrConfigException("Steam sent a relay list that could not be read.", ex);
        }
    }

    private static RelayLocation? ReadLocation(string code, SdrPop? pop)
    {
        // Some locations are listed without relays, and Valve's test clusters are not for players.
        if (pop?.Relays is null || IsCloudTest(code) || IsCloudTest(pop.Desc)) return null;

        List<Relay> relays = pop.Relays
            .Where(relay => ParseAddress(relay?.Ipv4) is not null)
            .Select(relay => new Relay(ParseAddress(relay!.Ipv4)!, ReadPorts(relay.PortRange)))
            .DistinctBy(relay => relay.Address)
            .ToList();

        string name = string.IsNullOrWhiteSpace(pop.Desc) ? code : pop.Desc.Trim();
        return relays.Count == 0 ? null : new RelayLocation(code, name, relays);
    }

    private static bool IsCloudTest(string? text) =>
        text?.Contains("cloud-test", StringComparison.OrdinalIgnoreCase) == true;

    /// <summary>
    /// Accepts plain dotted IPv4 addresses only. They end up in firewall rules, where anything
    /// looser could block far more than one relay.
    /// </summary>
    private static IPAddress? ParseAddress(string? text)
    {
        string? candidate = text?.Trim();

        return IPAddress.TryParse(candidate, out IPAddress? address)
               && address.AddressFamily == AddressFamily.InterNetwork
               && address.ToString() == candidate
            ? address
            : null;
    }

    /// <summary>Port ranges arrive as [low, high] and differ between locations.</summary>
    private static PortRange ReadPorts(int[]? range) =>
        range is [int low, int high, ..] && PortRange.IsValid(low, high)
            ? new PortRange(low, high)
            : PortRange.SteamDefault;
}

/// <summary>The parts of Steam's answer that matter here. An error only has a message.</summary>
internal sealed record SdrConfig(Dictionary<string, SdrPop?>? Pops = null, string? Message = null);

internal sealed record SdrPop(string? Desc = null, SdrRelay?[]? Relays = null);

internal sealed record SdrRelay(string? Ipv4 = null, int[]? PortRange = null);

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.SnakeCaseLower)]
[JsonSerializable(typeof(SdrConfig))]
internal sealed partial class SdrConfigJson : JsonSerializerContext;
