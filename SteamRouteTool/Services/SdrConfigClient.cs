using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services;

/// <summary>Raised when a relay list cannot be downloaded or understood. The message is meant for the user.</summary>
internal sealed class SdrConfigException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>Looks up the relay locations a Steam app can use.</summary>
internal interface IRelayDirectory
{
    /// <exception cref="SdrConfigException">Steam was unreachable or sent nothing usable.</exception>
    Task<IReadOnlyList<RelayLocation>> GetLocationsAsync(int appId, CancellationToken cancellationToken);
}

/// <summary>
/// Downloads Valve's Steam Datagram Relay configuration, the same public list the games use.
/// </summary>
internal sealed class SdrConfigClient : IRelayDirectory
{
    private readonly HttpClient _http;

    public SdrConfigClient()
        : this(new SocketsHttpHandler { AutomaticDecompression = DecompressionMethods.All })
    {
    }

    internal SdrConfigClient(HttpMessageHandler handler)
    {
        _http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(20) };
        _http.DefaultRequestHeaders.UserAgent.Add(new ProductInfoHeaderValue("SteamRouteTool", AppInfo.Version));
    }

    public async Task<IReadOnlyList<RelayLocation>> GetLocationsAsync(int appId, CancellationToken cancellationToken)
    {
        string url = $"https://api.steampowered.com/ISteamApps/GetSDRConfig/v1?appid={appId}";

        try
        {
            using HttpResponseMessage response = await _http.GetAsync(url, cancellationToken).ConfigureAwait(false);
            byte[] body = await response.Content.ReadAsByteArrayAsync(cancellationToken).ConfigureAwait(false);

            if (!response.IsSuccessStatusCode) throw new SdrConfigException(DescribeFailure(response, body, appId));
            return SdrConfigParser.Parse(body);
        }
        catch (Exception ex) when (ex is HttpRequestException or IOException or OperationCanceledException)
        {
            // A timeout also arrives as a cancellation, but one that nobody asked for.
            cancellationToken.ThrowIfCancellationRequested();
            throw new SdrConfigException("Steam could not be reached. Check your connection and try again.", ex);
        }
    }

    // Steam answers an unknown app ID with HTTP 500 and {"success":false,"message":"..."}.
    private static string DescribeFailure(HttpResponseMessage response, byte[] body, int appId) =>
        SdrConfigParser.TryReadError(body) is string reason
            ? $"Steam has no relay list for app ID {appId} ({reason}). Check the ID and try again."
            : $"Steam answered with an error ({(int)response.StatusCode} {response.ReasonPhrase}). Try again later.";
}
