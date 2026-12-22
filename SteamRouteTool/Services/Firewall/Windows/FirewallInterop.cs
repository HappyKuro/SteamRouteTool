using System.Runtime.InteropServices;

namespace SteamRouteTool.Services.Firewall.Windows;

// The parts of the Windows Firewall COM API (netfw.h) this tool uses. They are declared by hand
// because "dotnet build" cannot generate them from the type library.
//
// COM finds members by position: never reorder, insert or remove one.

[ComImport]
[Guid("98325047-C671-4174-8D81-DEFCD3F03186")]
internal interface INetFwPolicy2
{
    /// <summary>Bit mask of the network profiles in use right now.</summary>
    int CurrentProfileTypes { get; }

    bool GetFirewallEnabled(int profile);

    void SetFirewallEnabled(int profile, bool enabled);

    object GetExcludedInterfaces(int profile);

    void SetExcludedInterfaces(int profile, object interfaces);

    bool GetBlockAllInboundTraffic(int profile);

    void SetBlockAllInboundTraffic(int profile, bool block);

    bool GetNotificationsDisabled(int profile);

    void SetNotificationsDisabled(int profile, bool disabled);

    bool GetUnicastResponsesToMulticastBroadcastDisabled(int profile);

    void SetUnicastResponsesToMulticastBroadcastDisabled(int profile, bool disabled);

    INetFwRules Rules { get; }

    // The members after this one are not used.
}

[ComImport]
[Guid("9C4C6277-5027-441E-AFAE-CA1F542DA009")]
internal interface INetFwRules
{
    int Count { get; }

    void Add(INetFwRule rule);

    void Remove(string name);

    INetFwRule Item(string name);

    /// <summary>An IEnumVARIANT over the rules.</summary>
    object NewEnum { [return: MarshalAs(UnmanagedType.IUnknown)] get; }
}

[ComImport]
[Guid("AF230D27-BABA-4E42-ACED-F524F22CFCE2")]
internal interface INetFwRule
{
    string Name { get; set; }

    string Description { get; set; }

    string ApplicationName { get; set; }

    string ServiceName { get; set; }

    int Protocol { get; set; }

    string LocalPorts { get; set; }

    string RemotePorts { get; set; }

    string LocalAddresses { get; set; }

    string RemoteAddresses { get; set; }

    string IcmpTypesAndCodes { get; set; }

    int Direction { get; set; }

    object Interfaces { get; set; }

    string InterfaceTypes { get; set; }

    bool Enabled { get; set; }

    string Grouping { get; set; }

    int Profiles { get; set; }

    bool EdgeTraversal { get; set; }

    int Action { get; set; }
}
