using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading;
using System.Threading.Tasks;
using SteamRouteTool.Models;
using SteamRouteTool.Services;
using SteamRouteTool.Services.Firewall;
using SteamRouteTool.ViewModels;

namespace SteamRouteTool.Tests;

internal static class Sample
{
    public static readonly PortRange Ports = new(27015, 27060);

    public static readonly RelayLocation Amsterdam = Location("ams", "Amsterdam (Netherlands)", "10.0.1.1", "10.0.1.2");
    public static readonly RelayLocation Tokyo = Location("tyo", "Tokyo Koto City (Japan)", "10.0.2.1", "10.0.2.2", "10.0.2.3");
    public static readonly RelayLocation Warsaw = Location("waw", "Warsaw (Poland)", "10.0.3.1");

    /// <summary>In the order Steam might send them, which is not sorted.</summary>
    public static readonly IReadOnlyList<RelayLocation> Locations = [Warsaw, Amsterdam, Tokyo];

    public static RelayLocation Location(string code, string name, params string[] addresses) =>
        new(code, name, addresses.Select(address => new Relay(IPAddress.Parse(address), Ports)).ToList());

    public static List<IPAddress> Addresses(params string[] addresses) => addresses.Select(IPAddress.Parse).ToList();

    public static LocationBlock Block(RelayLocation location) => new(location.Code, location.Relays);

    /// <summary>A state as "ams=10.0.1.1,10.0.1.2 tyo=10.0.2.3", which is easy to compare and to read.</summary>
    public static string Describe(FirewallState state) => string.Join(" ", state.Blocked
        .OrderBy(entry => entry.Key, StringComparer.Ordinal)
        .Select(entry => $"{entry.Key}={string.Join(",", entry.Value.Select(address => address.ToString()).Order(StringComparer.Ordinal))}"));
}

/// <summary>Serves relay lists by app ID. Unknown IDs fail the way Steam does.</summary>
internal sealed class FakeDirectory : IRelayDirectory
{
    public Dictionary<int, Func<Task<IReadOnlyList<RelayLocation>>>> Games { get; } = new()
    {
        [440] = () => Task.FromResult(Sample.Locations),
    };

    public List<int> Requests { get; } = [];

    public async Task<IReadOnlyList<RelayLocation>> GetLocationsAsync(int appId, CancellationToken cancellationToken)
    {
        Requests.Add(appId);
        if (!Games.TryGetValue(appId, out var load)) throw new SdrConfigException($"No relays for {appId}.");

        IReadOnlyList<RelayLocation> locations = await load();
        cancellationToken.ThrowIfCancellationRequested();
        return locations;
    }
}

/// <summary>Remembers what it was told to block. Everything can be held back or made to fail.</summary>
internal sealed class FakeFirewall : IRouteFirewall
{
    public Dictionary<string, List<IPAddress>> Blocked { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Every write, as "location:relay count" entries.</summary>
    public List<string> Writes { get; } = [];

    public int Reads { get; private set; }

    public bool IsFirewallOn { get; set; } = true;

    public bool SurvivesRestart { get; set; } = true;

    public FirewallException? ReadError { get; set; }

    public FirewallException? WriteError { get; set; }

    /// <summary>When set, reads wait for it.</summary>
    public TaskCompletionSource? ReadGate { get; set; }

    /// <summary>When set, writes wait for it.</summary>
    public TaskCompletionSource? WriteGate { get; set; }

    public string Name => "The firewall";

    public string RulesHint => "Somewhere.";

    public string? AccessProblem { get; set; }

    public async Task<FirewallState> ReadAsync()
    {
        Reads++;
        if (ReadGate is not null) await ReadGate.Task;
        return ReadError is null ? State() : throw ReadError;
    }

    public async Task<FirewallState> ApplyAsync(IReadOnlyCollection<LocationBlock> blocks)
    {
        Writes.Add(string.Join(" ", blocks.Select(block => $"{block.LocationCode}:{block.Relays.Count}").Order(StringComparer.Ordinal)));
        if (WriteGate is not null) await WriteGate.Task;
        if (WriteError is not null) throw WriteError;

        foreach (LocationBlock block in blocks)
        {
            Blocked[block.LocationCode] = block.Relays.Select(relay => relay.Address).ToList();
        }

        return State();
    }

    public async Task<FirewallState> ClearAsync()
    {
        if (WriteGate is not null) await WriteGate.Task;
        if (WriteError is not null) throw WriteError;

        Blocked.Clear();
        return State();
    }

    private FirewallState State() => FirewallState.From(Blocked.Select(entry => (entry.Key, entry.Value.AsEnumerable()))) with
    {
        IsFirewallOn = IsFirewallOn,
        SurvivesRestart = SurvivesRestart,
    };
}

/// <summary>Answers with a fixed latency per address, or not at all.</summary>
internal sealed class FakePinger : IPinger
{
    public Dictionary<string, int?> Latencies { get; } = [];

    public List<string> Pinged { get; } = [];

    /// <summary>When set, replies wait for it.</summary>
    public TaskCompletionSource? Gate { get; set; }

    public async Task<int?> PingAsync(IPAddress address, CancellationToken cancellationToken)
    {
        Pinged.Add(address.ToString());
        if (Gate is not null) await Gate.Task;
        cancellationToken.ThrowIfCancellationRequested();
        return Latencies.TryGetValue(address.ToString(), out int? latency) ? latency : 30;
    }
}

internal sealed class FakeClipboard : IClipboard
{
    public string? Text { get; private set; }

    public bool IsBusy { get; set; }

    public Task<bool> TrySetTextAsync(string text)
    {
        if (!IsBusy) Text = text;
        return Task.FromResult(!IsBusy);
    }
}

internal sealed class FakeSettingsStore : ISettingsStore
{
    public Settings? Saved { get; private set; }

    public Settings Load() => Saved ?? new Settings();

    public void Save(Settings settings) => Saved = settings;
}

/// <summary>A main view model with everything around it faked.</summary>
internal sealed class TestApp
{
    public TestApp(Settings? settings = null)
    {
        Main = new MainViewModel(Directory, Firewall, Pinger, Clipboard, SettingsStore, settings ?? new Settings());
    }

    public FakeDirectory Directory { get; } = new();

    public FakeFirewall Firewall { get; } = new();

    public FakePinger Pinger { get; } = new();

    public FakeClipboard Clipboard { get; } = new();

    public FakeSettingsStore SettingsStore { get; } = new();

    public MainViewModel Main { get; }

    public LocationViewModel this[string code] => Main.Routes.Locations.Single(location => location.Code == code);

    public static async Task<TestApp> StartAsync(Action<TestApp>? prepare = null)
    {
        var app = new TestApp();
        prepare?.Invoke(app);
        await app.Main.StartAsync();
        return app;
    }
}
