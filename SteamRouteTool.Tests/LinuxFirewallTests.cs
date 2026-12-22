using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipelines;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using SteamRouteTool.Models;
using SteamRouteTool.Services.Firewall;
using SteamRouteTool.Services.Firewall.Linux;
using Xunit;

namespace SteamRouteTool.Tests;

public sealed class LinuxFirewallTests : IDisposable
{
    private readonly TemporaryFolder _root = new();
    private readonly FakeLinux _linux = new();
    private readonly NftablesFirewall _firewall;

    public LinuxFirewallTests()
    {
        Directory.CreateDirectory(_root.PathTo("run/systemd/system"));
        Directory.CreateDirectory(_root.PathTo("etc/systemd/system"));
        _firewall = new NftablesFirewall(_linux, new BootRules(_linux, _root.Path));
    }

    private string RulesPath => _root.PathTo("etc/steamroutetool/rules.nft");

    private string ServicePath => _root.PathTo("etc/systemd/system/steamroutetool.service");

    public void Dispose() => _root.Dispose();

    [Fact]
    public void The_script_replaces_the_table_in_one_step()
    {
        string script = NftRuleset.Write(new Dictionary<string, NftLocation>
        {
            ["ams"] = new(Sample.Addresses("10.0.1.1", "10.0.1.2"), [new(27015, 27060), new(27061, 27070), new(443, 443)]),
        });

        Assert.Equal(
            """
            # Created by SteamRouteTool.
            add table inet steamroutetool
            delete table inet steamroutetool
            table inet steamroutetool {
            	set relays_ams {
            		type ipv4_addr
            		elements = { 10.0.1.1, 10.0.1.2 }
            	}
            	set ports_ams {
            		type inet_service
            		flags interval
            		elements = { 443, 27015-27070 }
            	}
            	chain output {
            		type filter hook output priority 0; policy accept;
            		ip daddr @relays_ams udp dport @ports_ams drop
            		ip daddr @relays_ams tcp dport @ports_ams drop
            		ip daddr @relays_ams ip protocol icmp drop
            	}
            }

            """.ReplaceLineEndings("\n"),
            script);
    }

    [Fact]
    public void Listings_are_read_the_way_nft_prints_them()
    {
        // nft puts two addresses on a line and may add settings of its own.
        Dictionary<string, NftLocation> locations = NftRuleset.Read(
            """
            table inet steamroutetool {
            	set relays_sto2 {
            		type ipv4_addr
            		size 65535
            		elements = { 155.133.252.36, 155.133.252.37,
            			     155.133.252.38 }
            	}

            	set ports_sto2 {
            		type inet_service
            		flags interval
            		elements = { 443, 27015-27060 }
            	}

            	set relays_waw {
            		type ipv4_addr
            		elements = { 155.133.230.98 }
            	}

            	chain output {
            		type filter hook output priority filter; policy accept;
            		ip daddr @relays_sto2 udp dport @ports_sto2 drop
            	}
            }
            """);

        Assert.Equal(["sto2", "waw"], locations.Keys.Order());
        Assert.Equal(Sample.Addresses("155.133.252.36", "155.133.252.37", "155.133.252.38"), locations["sto2"].Addresses);
        Assert.Equal([new(443, 443), new(27015, 27060)], locations["STO2"].Ports);

        // Ports that went missing must not make later changes fail.
        Assert.Equal([PortRange.SteamDefault], locations["waw"].Ports);
        NftRuleset.Write(locations);
    }

    [Theory]
    [InlineData("ams; flush ruleset")]
    [InlineData("ams }")]
    [InlineData("a b")]
    [InlineData("a\nb")]
    [InlineData("ams\n")]
    [InlineData("")]
    public void Nothing_but_plain_codes_gets_into_the_script(string code)
    {
        var locations = new Dictionary<string, NftLocation> { [code] = new(Sample.Addresses("10.0.1.1"), [Sample.Ports]) };

        Assert.Throws<FirewallException>(() => NftRuleset.Write(locations));
    }

    [Fact]
    public async Task Locations_are_blocked_and_unblocked_one_by_one()
    {
        Assert.Equal("", Sample.Describe(await _firewall.ReadAsync()));

        FirewallState state = await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam), Sample.Block(Sample.Tokyo)]);
        Assert.Equal("ams=10.0.1.1,10.0.1.2 tyo=10.0.2.1,10.0.2.2,10.0.2.3", Sample.Describe(state));

        state = await _firewall.ApplyAsync([new LocationBlock("ams", []), new LocationBlock("tyo", [Sample.Tokyo.Relays[2]])]);
        Assert.Equal("tyo=10.0.2.3", Sample.Describe(state));
        Assert.Equal("tyo=10.0.2.3", Sample.Describe(await _firewall.ReadAsync()));

        state = await _firewall.ClearAsync();
        Assert.Equal("", Sample.Describe(state));
        Assert.Null(_linux.Table);
    }

    [Fact]
    public async Task Blocks_are_loaded_again_after_a_restart()
    {
        FirewallState state = await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam)]);

        Assert.True(state.SurvivesRestart);
        Assert.Matches(@"(?m)^ExecStart=/usr/sbin/nft -f .*[/\\]etc/steamroutetool[/\\]rules\.nft$", File.ReadAllText(ServicePath));
        Assert.Contains("After=nftables.service", File.ReadAllText(ServicePath));
        Assert.Equal(["daemon-reload", "enable steamroutetool.service"], _linux.SystemctlCalls);

        // What is loaded at the next start is exactly what was applied, now and after each change.
        Assert.Equal(_linux.LastScript, File.ReadAllText(RulesPath));
        await _firewall.ApplyAsync([Sample.Block(Sample.Tokyo)]);
        Assert.Equal(_linux.LastScript, File.ReadAllText(RulesPath));
        Assert.Equal(2, _linux.SystemctlCalls.Count);
    }

    [Fact]
    public async Task Nothing_is_left_behind_once_everything_is_unblocked()
    {
        await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam)]);
        await _firewall.ApplyAsync([new LocationBlock("ams", [])]);

        Assert.False(File.Exists(ServicePath));
        Assert.False(Directory.Exists(Path.GetDirectoryName(RulesPath)));
        Assert.Contains("disable steamroutetool.service", _linux.SystemctlCalls);
    }

    [Fact]
    public async Task Blocking_works_where_nothing_can_be_loaded_at_the_start()
    {
        // systemd refuses.
        _linux.SystemctlExitCode = 1;
        FirewallState state = await _firewall.ApplyAsync([Sample.Block(Sample.Amsterdam)]);
        Assert.Equal("ams=10.0.1.1,10.0.1.2", Sample.Describe(state));
        Assert.False(state.SurvivesRestart);
        Assert.False(File.Exists(ServicePath));

        // There is no systemd at all.
        Directory.Delete(_root.PathTo("run/systemd"), recursive: true);
        _linux.SystemctlCalls.Clear();
        state = await _firewall.ApplyAsync([Sample.Block(Sample.Tokyo)]);
        Assert.False(state.SurvivesRestart);
        Assert.Empty(_linux.SystemctlCalls);
    }

    [Fact]
    public async Task Problems_are_explained()
    {
        _linux.NftError = "Error: Could not process rule: Operation not supported\nadd table inet steamroutetool\n^^^^";
        var error = await Assert.ThrowsAsync<FirewallException>(() => _firewall.ReadAsync());
        Assert.Equal("nftables reported: Error: Could not process rule: Operation not supported", error.Message);

        _linux.IsNftInstalled = false;
        error = await Assert.ThrowsAsync<FirewallException>(() => _firewall.ReadAsync());
        Assert.Contains("Install the nftables package", error.Message);
    }

    [Fact]
    public async Task The_helper_does_everything_the_firewall_does()
    {
        int started = 0;
        var client = new RootHelperClient(() =>
        {
            started++;
            return new PipedHelper(_firewall);
        });

        Assert.Equal("", Sample.Describe(await client.ReadAsync()));
        FirewallState state = await client.ApplyAsync([Sample.Block(Sample.Amsterdam), Sample.Block(Sample.Tokyo)]);
        Assert.Equal("ams=10.0.1.1,10.0.1.2 tyo=10.0.2.1,10.0.2.2,10.0.2.3", Sample.Describe(state));
        Assert.True(state.SurvivesRestart);
        Assert.Contains("elements = { 27015-27060 }", _linux.LastScript);
        Assert.Equal("", Sample.Describe(await client.ClearAsync()));

        // One password prompt is enough.
        Assert.Equal(1, started);
    }

    [Fact]
    public async Task The_helper_passes_problems_on_and_keeps_going()
    {
        var client = new RootHelperClient(() => new PipedHelper(_firewall));
        _linux.NftError = "Error: something";

        var error = await Assert.ThrowsAsync<FirewallException>(() => client.ReadAsync());
        Assert.Contains("something", error.Message);
        Assert.False(error.IsAccessDenied);

        _linux.NftError = null;
        Assert.Equal("", Sample.Describe(await client.ReadAsync()));
    }

    [Fact]
    public async Task A_cancelled_password_prompt_can_be_repeated()
    {
        int started = 0;
        var client = new RootHelperClient(() => new PipedHelper(started++ == 0 ? null : _firewall));

        var error = await Assert.ThrowsAsync<FirewallException>(() => client.ReadAsync());
        Assert.True(error.IsAccessDenied);

        Assert.Equal("", Sample.Describe(await client.ReadAsync()));
        Assert.Equal(2, started);
    }

    [Theory]
    [InlineData("not json")]
    [InlineData("null")]
    [InlineData("""{"action":"destroy"}""")]
    [InlineData("""{"action":"apply","locations":[{"code":"ams; flush ruleset","relays":[{"address":"10.0.1.1","low":1,"high":2}]}]}""")]
    [InlineData("""{"action":"apply","locations":[{"code":"ams","relays":[{"address":"0.0.0.0/0","low":1,"high":2}]}]}""")]
    [InlineData("""{"action":"apply","locations":[{"code":"ams","relays":[{"address":"10.0.1.1 } drop","low":1,"high":2}]}]}""")]
    [InlineData("""{"action":"apply","locations":[{"code":"ams","relays":[{"address":"10.0.1.1","low":1,"high":70000}]}]}""")]
    public async Task The_helper_refuses_anything_that_is_not_a_plain_request(string request)
    {
        using var replies = new StringWriter();

        await RootHelper.RunAsync(new StringReader(request), replies, _firewall);

        Assert.Contains("\"error\":\"", replies.ToString());
        Assert.Null(_linux.LastScript);
    }

    /// <summary>Runs the helper in this process, connected the way the real one is.</summary>
    private sealed class PipedHelper : IHelperProcess
    {
        /// <param name="firewall">What the helper controls, or null for one that ends right away.</param>
        public PipedHelper(IRouteFirewall? firewall)
        {
            var requests = new Pipe();
            var replies = new Pipe();
            Requests = new StreamWriter(requests.Writer.AsStream());
            Replies = new StreamReader(replies.Reader.AsStream());
            _ = Task.Run(async () =>
            {
                using var reader = new StreamReader(requests.Reader.AsStream());
                using var writer = new StreamWriter(replies.Writer.AsStream());
                if (firewall is not null) await RootHelper.RunAsync(reader, writer, firewall);
            });
        }

        public TextWriter Requests { get; }

        public TextReader Replies { get; }

        public Task<FirewallException> ExplainEndAsync() =>
            Task.FromResult(new FirewallException("Dismissed.") { IsAccessDenied = true });

        public void Dispose()
        {
        }
    }

    /// <summary>Stands in for nft and systemctl, and keeps the table like the kernel would.</summary>
    private sealed class FakeLinux : ICommandRunner
    {
        public bool IsNftInstalled { get; set; } = true;

        /// <summary>When set, nft fails with this.</summary>
        public string? NftError { get; set; }

        public int SystemctlExitCode { get; set; }

        public List<string> SystemctlCalls { get; } = [];

        public string? LastScript { get; private set; }

        /// <summary>The sets in the table by name, or null when there is no table.</summary>
        public Dictionary<string, string[]>? Table { get; private set; }

        public string? Find(string command) => command != "nft" || IsNftInstalled ? "/usr/sbin/" + command : null;

        public CommandResult Run(string path, IReadOnlyList<string> arguments, string input = "")
        {
            string command = string.Join(' ', arguments);
            if (path.EndsWith("systemctl"))
            {
                SystemctlCalls.Add(command);
                return new CommandResult(SystemctlExitCode, "", "Failed.");
            }

            if (NftError is not null) return new CommandResult(1, "", NftError);
            return command switch
            {
                "list tables" => Succeed("table inet firewalld\n" + (Table is null ? "" : "table inet steamroutetool\n")),
                "-n list table inet steamroutetool" when Table is not null => Succeed(Print()),
                "-f -" => Load(input),
                _ => new CommandResult(1, "", "Error: No such file or directory"),
            };
        }

        private static CommandResult Succeed(string output) => new(0, output, "");

        private CommandResult Load(string script)
        {
            Assert.DoesNotContain('\r', script);
            LastScript = script;
            Table = script.Contains("table inet steamroutetool {")
                ? Regex.Matches(script, @"set (\w+) \{[^}]*elements = \{ ([^}]*) \}").ToDictionary(
                    set => set.Groups[1].Value,
                    set => set.Groups[2].Value.Split(", "))
                : null;
            return Succeed("");
        }

        /// <summary>Prints like nft: two elements per line, the next ones aligned below.</summary>
        private string Print()
        {
            var text = new StringBuilder("table inet steamroutetool {\n");
            foreach ((string name, string[] elements) in Table!)
            {
                string type = name.StartsWith("ports_") ? "inet_service\n\t\tflags interval" : "ipv4_addr";
                string list = string.Join(",\n\t\t\t     ", elements.Chunk(2).Select(line => string.Join(", ", line)));
                text.Append($"\tset {name} {{\n\t\ttype {type}\n\t\telements = {{ {list} }}\n\t}}\n\n");
            }

            return text.Append("\tchain output {\n\t\ttype filter hook output priority filter; policy accept;\n\t}\n}\n").ToString();
        }
    }
}
