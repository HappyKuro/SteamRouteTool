using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading.Tasks;
using SteamRouteTool.Services.Firewall;
using SteamRouteTool.Services.Firewall.Windows;
using Xunit;

namespace SteamRouteTool.Tests;

public class WindowsFirewallTests
{
    private readonly MemoryRuleStore _store = new();
    private readonly WindowsFirewall _firewall;

    public WindowsFirewallTests()
    {
        _firewall = new WindowsFirewall(() => _store, isAdministrator: true);
    }

    [Fact]
    public async Task Blocking_a_location_adds_one_rule_per_protocol()
    {
        FirewallState state = await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam)]);

        Assert.Equal("ams=10.0.1.1,10.0.1.2", Sample.Describe(state));
        Assert.Equal(
            ["SteamRouteTool-UDP-ams", "SteamRouteTool-TCP-ams", "SteamRouteTool-ICMP-ams"],
            _store.Rules.Select(rule => rule.Name));
        Assert.Equal(
            [RuleProtocol.Udp, RuleProtocol.Tcp, RuleProtocol.Icmp],
            _store.Rules.Select(rule => rule.Protocol));

        // ICMP has no ports, and Windows rejects a rule that claims otherwise.
        Assert.Equal(["27015-27060", "27015-27060", null], _store.Rules.Select(rule => rule.RemotePorts));
        Assert.All(_store.Rules, rule => Assert.Equal(Sample.Addresses("10.0.1.1", "10.0.1.2"), rule.RemoteAddresses));
    }

    [Fact]
    public async Task Blocking_again_replaces_the_rules()
    {
        await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam)]);
        await _firewall.ApplyAsync([new LocationBlock("ams", [Sample.Amsterdam.Relays[1]])]);

        Assert.Equal(3, _store.Rules.Count);
        Assert.All(_store.Rules, rule => Assert.Equal(Sample.Addresses("10.0.1.2"), rule.RemoteAddresses));
    }

    [Fact]
    public async Task Unblocking_a_location_leaves_the_others_alone()
    {
        await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam), Sample.Block(Sample.Tokyo)]);
        FirewallState state = await _firewall.ApplyAsync([new LocationBlock("ams", [])]);

        Assert.Equal("tyo=10.0.2.1,10.0.2.2,10.0.2.3", Sample.Describe(state));
        Assert.Equal(3, _store.Rules.Count);
    }

    [Fact]
    public async Task Only_rules_that_really_block_count()
    {
        // Switched off by hand in Windows Firewall.
        _store.Add("SteamRouteTool-UDP-ams", RuleProtocol.Udp, isBlocking: false);
        // The game itself uses UDP, so these two alone do not keep it out.
        _store.Add("SteamRouteTool-TCP-tyo", RuleProtocol.Tcp);
        _store.Add("SteamRouteTool-ICMP-tyo", RuleProtocol.Icmp);
        // Not from this tool.
        _store.Add("Something else-UDP-waw", RuleProtocol.Udp);

        Assert.Equal("", Sample.Describe(await _firewall.ReadAsync()));
    }

    [Fact]
    public async Task Rules_from_before_1_0_3_are_recognised_and_replaced()
    {
        _store.Add("SteamRouteTool-ams", RuleProtocol.Udp);
        Assert.Equal("ams=10.0.1.1", Sample.Describe(await _firewall.ReadAsync()));

        await _firewall.ApplyAsync([new LocationBlock("ams", [])]);
        Assert.Empty(_store.Rules);
    }

    [Fact]
    public async Task Clearing_removes_every_rule_of_this_tool_and_nothing_else()
    {
        await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam)]);
        _store.Add("SteamRouteTool-UDP-ams", RuleProtocol.Udp); // Windows allows two rules with one name.
        _store.Add("SteamRouteTool-old", RuleProtocol.Udp);
        _store.Add("Steam", RuleProtocol.Udp);

        Assert.Equal("", Sample.Describe(await _firewall.ClearAsync()));
        Assert.Equal(["Steam"], _store.Rules.Select(rule => rule.Name));
    }

    [Fact]
    public async Task Rules_of_the_old_tool_are_cleaned_up_at_the_start()
    {
        _store.Add("TF2RoutingTool-ams", RuleProtocol.Udp);
        _store.Add("SteamRouteTool-UDP-ams", RuleProtocol.Udp);

        await _firewall.ReadAsync();

        Assert.Equal(["SteamRouteTool-UDP-ams"], _store.Rules.Select(rule => rule.Name));
    }

    [Fact]
    public async Task Rules_can_be_read_without_permission_to_clean_up()
    {
        _store.Add("TF2RoutingTool-ams", RuleProtocol.Udp);
        _store.Add("SteamRouteTool-UDP-ams", RuleProtocol.Udp);
        _store.IsReadOnly = true;

        Assert.Equal("ams=10.0.1.1", Sample.Describe(await _firewall.ReadAsync()));
        await Assert.ThrowsAsync<FirewallException>(() => _firewall.ClearAsync());
    }

    [Fact]
    public async Task A_firewall_that_is_off_is_noticed()
    {
        _store.IsFirewallOn = false;

        Assert.False((await _firewall.ReadAsync()).IsFirewallOn);
    }

    [Fact]
    public void Missing_administrator_rights_are_explained()
    {
        Assert.Null(_firewall.AccessProblem);
        Assert.NotNull(new WindowsFirewall(() => _store, isAdministrator: false).AccessProblem);
    }

    [Fact]
    public void A_rule_without_addresses_cannot_exist()
    {
        // Windows would apply it to every address there is.
        Assert.Throws<ArgumentException>(() => new BlockRule("name", RuleProtocol.Udp, [], "27015", "text"));
    }

    [Theory]
    [InlineData(17, "27015-27060,27070")]
    [InlineData(6, "27015-27060,27070")]
    [InlineData(1, null)]
    public void Windows_accepts_the_rules(int protocol, string? ports)
    {
        if (!OperatingSystem.IsWindows()) return;

        // Real Windows Firewall objects, but they are never added to the firewall.
        List<IPAddress> addresses = Sample.Addresses("155.133.248.36", "155.133.248.37");
        var source = new BlockRule("SteamRouteTool-UDP-test", (RuleProtocol)protocol, addresses, ports, "A test");

        INetFwRule rule = WindowsFirewallRuleStore.CreateRule(source);
        StoredRule stored = WindowsFirewallRuleStore.Read(rule);

        Assert.Equal(source.Name, stored.Name);
        Assert.Equal(source.Protocol, stored.Protocol);
        Assert.Equal(addresses, stored.RemoteAddresses);
        Assert.True(stored.IsBlocking);
        Assert.Equal("A test", rule.Description);
        Assert.Equal("SteamRouteTool", rule.Grouping);
        if (ports is not null) Assert.Equal(ports, rule.RemotePorts);
    }

    /// <summary>A rule store in memory that, like Windows, allows several rules with one name.</summary>
    private sealed class MemoryRuleStore : IFirewallRuleStore
    {
        private readonly HashSet<BlockRule> _inactive = [];

        public List<BlockRule> Rules { get; } = [];

        public bool IsFirewallOn { get; set; } = true;

        public bool IsReadOnly { get; set; }

        public void Add(BlockRule rule)
        {
            CheckAccess();
            Rules.Add(rule);
        }

        public void Add(string name, RuleProtocol protocol, bool isBlocking = true)
        {
            var rule = new BlockRule(name, protocol, Sample.Addresses("10.0.1.1"), null, "");
            Rules.Add(rule);
            if (!isBlocking) _inactive.Add(rule);
        }

        public IReadOnlyList<StoredRule> Find(string namePrefix) => Rules
            .Where(rule => rule.Name.StartsWith(namePrefix, StringComparison.OrdinalIgnoreCase))
            .Select(rule => new StoredRule(rule.Name, rule.Protocol, rule.RemoteAddresses, !_inactive.Contains(rule)))
            .ToList();

        public void RemoveAll(string name)
        {
            CheckAccess();
            Rules.RemoveAll(rule => rule.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
        }

        private void CheckAccess()
        {
            if (IsReadOnly) throw new FirewallException("No access.") { IsAccessDenied = true };
        }
    }
}
