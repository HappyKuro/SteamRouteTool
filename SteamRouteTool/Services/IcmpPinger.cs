using System;
using System.Net;
using System.Net.NetworkInformation;
using System.Threading;
using System.Threading.Tasks;

namespace SteamRouteTool.Services;

/// <summary>Measures how long a server takes to answer.</summary>
internal interface IPinger
{
    /// <summary>Returns the round trip in milliseconds, or null when there was no answer.</summary>
    Task<int?> PingAsync(IPAddress address, CancellationToken cancellationToken);
}

/// <summary>Sends a single ICMP echo per measurement.</summary>
internal sealed class IcmpPinger(TimeSpan timeout) : IPinger
{
    public async Task<int?> PingAsync(IPAddress address, CancellationToken cancellationToken)
    {
        using var ping = new Ping();
        try
        {
            PingReply reply = await ping
                .SendPingAsync(address, timeout, cancellationToken: cancellationToken)
                .ConfigureAwait(false);

            return reply.Status == IPStatus.Success ? (int)reply.RoundtripTime : null;
        }
        catch (PingException)
        {
            // The echo never left this computer: no network, or a firewall rule stopped it.
            cancellationToken.ThrowIfCancellationRequested();
            return null;
        }
        catch (PlatformNotSupportedException)
        {
            // Linux without permission for raw sockets and without a "ping" command to fall back on.
            return null;
        }
    }
}
