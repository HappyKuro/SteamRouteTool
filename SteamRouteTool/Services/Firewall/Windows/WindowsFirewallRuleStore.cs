using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Runtime.Versioning;

namespace SteamRouteTool.Services.Firewall.Windows;

/// <summary>The real rule store: Windows Firewall through its COM API.</summary>
[SupportedOSPlatform("windows")]
internal sealed class WindowsFirewallRuleStore : IFirewallRuleStore
{
    private const string RuleGroup = "SteamRouteTool";

    private const int DirectionOutbound = 2;
    private const int ActionBlock = 0;
    private const int AllProfiles = int.MaxValue;

    /// <summary>Domain, private and public networks.</summary>
    private static readonly int[] Profiles = [1, 2, 4];

    /// <summary>Far more copies of one rule than could exist, so removal can never loop forever.</summary>
    private const int MaxCopies = 100;

    private readonly INetFwPolicy2 _policy;

    public WindowsFirewallRuleStore()
    {
        _policy = Guard(() => Create<INetFwPolicy2>("HNetCfg.FwPolicy2"));
    }

    public bool IsFirewallOn => Guard(() =>
    {
        int active = _policy.CurrentProfileTypes;
        return Profiles.Where(profile => (active & profile) != 0).All(_policy.GetFirewallEnabled);
    });

    public IReadOnlyList<StoredRule> Find(string namePrefix) => Guard(() =>
    {
        var found = new List<StoredRule>();
        foreach (INetFwRule rule in EnumerateRules())
        {
            try
            {
                if (rule.Name?.StartsWith(namePrefix, StringComparison.OrdinalIgnoreCase) == true)
                {
                    found.Add(Read(rule));
                }
            }
            catch (COMException ex)
            {
                Trace.WriteLine("Skipped an unreadable firewall rule: " + ex.Message);
            }
        }

        return found;
    });

    public void Add(BlockRule rule) => Guard(() =>
    {
        _policy.Rules.Add(CreateRule(rule));
        return true;
    });

    public void RemoveAll(string name) => Guard(() =>
    {
        INetFwRules rules = _policy.Rules;
        for (int copies = 0; Exists(rules, name); copies++)
        {
            if (copies == MaxCopies) throw new FirewallException($"Windows did not remove the firewall rule \"{name}\".");
            rules.Remove(name);
        }

        return true;
    });

    /// <summary>Builds a rule without saving it. Windows checks each value as it is set.</summary>
    internal static INetFwRule CreateRule(BlockRule source)
    {
        INetFwRule rule = Create<INetFwRule>("HNetCfg.FWRule");
        rule.Name = source.Name;
        rule.Description = source.Description;
        rule.Grouping = RuleGroup;
        rule.Direction = DirectionOutbound;
        rule.Action = ActionBlock;
        rule.Profiles = AllProfiles;
        rule.RemoteAddresses = string.Join(",", source.RemoteAddresses);

        // Ports only make sense once the protocol is known, so the order matters here.
        rule.Protocol = (int)source.Protocol;
        if (source.RemotePorts is not null) rule.RemotePorts = source.RemotePorts;

        rule.Enabled = true;
        return rule;
    }

    internal static StoredRule Read(INetFwRule rule) => new(
        rule.Name,
        (RuleProtocol)rule.Protocol,
        ParseAddresses(rule.RemoteAddresses),
        rule.Enabled && rule.Direction == DirectionOutbound && rule.Action == ActionBlock);

    /// <summary>Windows reports single addresses as "1.2.3.4/255.255.255.255", separated by commas.</summary>
    private static List<IPAddress> ParseAddresses(string? text)
    {
        var addresses = new List<IPAddress>();
        foreach (string entry in (text ?? string.Empty).Split(','))
        {
            string[] parts = entry.Trim().Split('/');
            bool isSingleAddress = parts.Length == 1 || parts[1] == "255.255.255.255";
            if (isSingleAddress && IPAddress.TryParse(parts[0], out IPAddress? address)) addresses.Add(address);
        }

        return addresses;
    }

    private IEnumerable<INetFwRule> EnumerateRules()
    {
        var rules = (IEnumVARIANT)_policy.Rules.NewEnum;
        var next = new object[1];
        int result;
        while ((result = rules.Next(1, next, IntPtr.Zero)) == 0)
        {
            yield return (INetFwRule)next[0];
        }

        // One damaged rule can end the listing early. The ones already read are still good.
        if (result < 0) Trace.WriteLine($"Windows stopped listing firewall rules early (0x{result:X8}).");
    }

    private static bool Exists(INetFwRules rules, string name)
    {
        try
        {
            return rules.Item(name) is not null;
        }
        catch (FileNotFoundException)
        {
            return false;
        }
    }

    private static T Create<T>(string progId) =>
        (T)Activator.CreateInstance(Type.GetTypeFromProgID(progId, throwOnError: true)!)!;

    /// <summary>Turns the exceptions COM calls end in into one with a message for the user.</summary>
    private static T Guard<T>(Func<T> call)
    {
        try
        {
            return call();
        }
        catch (UnauthorizedAccessException ex)
        {
            throw new FirewallException(
                "Changing firewall rules needs administrator rights. Close the tool and start it with \"Run as administrator\".",
                ex)
            {
                IsAccessDenied = true,
            };
        }
        catch (ArgumentException ex)
        {
            throw new FirewallException("Windows did not accept the rule: " + ex.Message.Trim(), ex);
        }
        catch (Exception ex) when (ex is COMException or IOException)
        {
            throw new FirewallException(
                "Check that the \"Windows Defender Firewall\" service is running. Windows reported: " + ex.Message.Trim(),
                ex);
        }
    }
}
