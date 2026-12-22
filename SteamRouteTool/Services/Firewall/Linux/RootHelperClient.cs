using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace SteamRouteTool.Services.Firewall.Linux;

/// <summary>A running helper and the lines going to and from it.</summary>
internal interface IHelperProcess : IDisposable
{
    TextWriter Requests { get; }

    TextReader Replies { get; }

    /// <summary>Explains why the helper ended.</summary>
    Task<FirewallException> ExplainEndAsync();
}

/// <summary>
/// Lets the window, which runs as a normal user, change the firewall through the
/// <see cref="RootHelper"/>. The helper is started when it is first needed, which asks for the
/// password, and then stays for the rest of the session.
/// </summary>
/// <param name="startHelper">Starts the helper. Called again if the last one has ended.</param>
internal sealed class RootHelperClient(Func<IHelperProcess> startHelper) : IRouteFirewall
{
    private readonly SemaphoreSlim _turn = new(1, 1);
    private IHelperProcess? _helper;

    public string Name => NftablesFirewall.DisplayName;

    public string RulesHint => NftablesFirewall.Hint;

    public string? AccessProblem => null;

    public Task<FirewallState> ReadAsync() => AskAsync(new HelperRequest(HelperAction.Read));

    public Task<FirewallState> ApplyAsync(IReadOnlyCollection<LocationBlock> blocks) => AskAsync(
        new HelperRequest(HelperAction.Apply) { Locations = blocks.Select(HelperLocation.From).ToArray() });

    public Task<FirewallState> ClearAsync() => AskAsync(new HelperRequest(HelperAction.Clear));

    private async Task<FirewallState> AskAsync(HelperRequest request)
    {
        string line = JsonSerializer.Serialize(request, HelperJson.Default.HelperRequest);

        await _turn.WaitAsync().ConfigureAwait(false);
        try
        {
            _helper ??= startHelper();
            HelperReply reply = await ExchangeAsync(_helper, line).ConfigureAwait(false);
            return reply.Error is null ? reply.ToState() : throw new FirewallException(reply.Error);
        }
        finally
        {
            _turn.Release();
        }
    }

    private async Task<HelperReply> ExchangeAsync(IHelperProcess helper, string request)
    {
        string? line = null;
        try
        {
            await helper.Requests.WriteLineAsync(request).ConfigureAwait(false);
            await helper.Requests.FlushAsync().ConfigureAwait(false);
            line = await helper.Replies.ReadLineAsync().ConfigureAwait(false);
            if (line is not null && JsonSerializer.Deserialize(line, HelperJson.Default.HelperReply) is HelperReply reply)
            {
                return reply;
            }
        }
        catch (IOException)
        {
            // The helper is gone, for example because the password prompt was cancelled.
        }
        catch (JsonException ex)
        {
            throw new FirewallException($"The firewall helper sent something unexpected: {line}", ex);
        }

        _helper = null;
        using (helper)
        {
            throw await helper.ExplainEndAsync().ConfigureAwait(false);
        }
    }
}
