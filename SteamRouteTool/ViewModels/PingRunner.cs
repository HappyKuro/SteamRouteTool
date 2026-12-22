using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using SteamRouteTool.Services;

namespace SteamRouteTool.ViewModels;

/// <summary>Pings relays, a limited number at a time, and shows each result as it comes in.</summary>
internal sealed class PingRunner(IPinger pinger, int maxConcurrent)
{
    private readonly SemaphoreSlim _slots = new(maxConcurrent);

    /// <param name="onResult">Called after each relay, for showing progress.</param>
    /// <exception cref="OperationCanceledException">The token was cancelled before every relay was done.</exception>
    public Task PingAsync(
        IReadOnlyCollection<RelayViewModel> relays,
        Action? onResult,
        CancellationToken cancellationToken) =>
        Task.WhenAll(relays.Select(relay => PingAsync(relay, onResult, cancellationToken)).ToList());

    private async Task PingAsync(RelayViewModel relay, Action? onResult, CancellationToken cancellationToken)
    {
        relay.BeginPing();
        try
        {
            await _slots.WaitAsync(cancellationToken);
            try
            {
                relay.SetLatency(await pinger.PingAsync(relay.Address, cancellationToken));
            }
            finally
            {
                _slots.Release();
            }
        }
        finally
        {
            relay.EndPing();
        }

        onResult?.Invoke();
    }
}
