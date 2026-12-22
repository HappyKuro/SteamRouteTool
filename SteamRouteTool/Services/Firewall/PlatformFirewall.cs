using System;
using System.Runtime.Versioning;
using SteamRouteTool.Services.Firewall.Linux;
using SteamRouteTool.Services.Firewall.Windows;

namespace SteamRouteTool.Services.Firewall;

/// <summary>Picks the firewall of the system the tool runs on.</summary>
internal static class PlatformFirewall
{
    public static IRouteFirewall Create()
    {
        if (OperatingSystem.IsWindows()) return CreateForWindows();
        if (OperatingSystem.IsLinux()) return CreateForLinux();
        throw new PlatformNotSupportedException("SteamRouteTool runs on Windows and Linux.");
    }

    [SupportedOSPlatform("windows")]
    private static IRouteFirewall CreateForWindows() =>
        new WindowsFirewall(() => new WindowsFirewallRuleStore(), Environment.IsPrivilegedProcess);

    private static IRouteFirewall CreateForLinux() =>
        Environment.IsPrivilegedProcess ? NftablesFirewall.Create() : new RootHelperClient(PkexecHelper.Start);
}
