using System.Collections.Generic;
using System.Net;

namespace SteamRouteTool.Models;

/// <summary>One relay server.</summary>
internal sealed record Relay(IPAddress Address, PortRange Ports);

/// <summary>A Valve point of presence: a data centre and the relays it runs.</summary>
/// <param name="Code">Valve's short code, e.g. "ams". Firewall rules are named after it.</param>
/// <param name="Name">Readable name, e.g. "Amsterdam (Netherlands)".</param>
internal sealed record RelayLocation(string Code, string Name, IReadOnlyList<Relay> Relays);
