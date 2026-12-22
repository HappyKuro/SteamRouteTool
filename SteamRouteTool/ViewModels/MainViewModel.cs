using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using SteamRouteTool.Models;
using SteamRouteTool.Services;
using SteamRouteTool.Services.Firewall;
using static SteamRouteTool.ViewModels.Wording;

namespace SteamRouteTool.ViewModels;

/// <summary>What the space for the route list shows.</summary>
internal enum ListState
{
    Loading,
    Failed,
    NoMatch,
    Ready,
}

/// <summary>A message that stays above the list until it is dismissed.</summary>
internal sealed record Notice(bool IsError, string Title, string Message);

/// <summary>
/// The main window: opens games, pings their relays and saves what the user blocks.
/// </summary>
/// <remarks>
/// Everything here runs on the UI thread. Slow work is awaited, so there is nothing to lock.
/// </remarks>
internal sealed class MainViewModel : ObservableObject
{
    private readonly IRelayDirectory _directory;
    private readonly IRouteFirewall _firewall;
    private readonly IClipboard _clipboard;
    private readonly ISettingsStore _settingsStore;
    private readonly PingRunner _pings;

    private readonly CancellationTokenSource _shutdown = new();
    private CancellationTokenSource? _load;
    private CancellationTokenSource? _sweep;

    /// <summary>What the firewall was last seen to hold, or null while that is not known.</summary>
    private FirewallState? _firewallState;

    /// <summary>Locations edited since the last write to the firewall.</summary>
    private readonly HashSet<LocationViewModel> _unsaved = [];

    /// <summary>The write to the firewall that is running, or the last one.</summary>
    private Task _saving = Task.CompletedTask;

    private Settings _settings;
    private SteamGame _game;
    private SteamGame? _loadingGame;
    private string? _loadError;
    private Notice? _notice;
    private Notice? _firewallNotice;
    private string _status = "";
    private bool _isPinging;
    private double _pingProgress;

    /// <summary>How many operations are running that an edit would get in the way of.</summary>
    private int _locks;

    public MainViewModel(
        IRelayDirectory directory,
        IRouteFirewall firewall,
        IPinger pinger,
        IClipboard clipboard,
        ISettingsStore settingsStore,
        Settings settings)
    {
        _directory = directory;
        _firewall = firewall;
        _clipboard = clipboard;
        _settingsStore = settingsStore;
        _settings = settings;
        _pings = new PingRunner(pinger, settings.MaxConcurrentPings);
        _game = SteamGame.FromAppId(settings.AppId);

        Routes = new RouteListViewModel(settings.Latency);
        Routes.BlocksEdited += OnBlocksEdited;
        GamePicker = new GamePickerViewModel(() => Game, OpenGameAsync);

        PingAll = new Command(PingAllAsync, () => !IsLoading && !IsPinging && Routes.Locations.Count > 0);
        PingRow = Command.On<RouteRowViewModel>(PingRowAsync);
        ToggleBlock = Command.On<RouteRowViewModel>(row => row.ToggleBlocked(), () => CanEdit);
        ToggleShownBlocks = new Command(Routes.ToggleShown, () => CanEdit && Routes.Shown.Count > 0);
        CopyAddresses = Command.On<RouteRowViewModel>(CopyAsync);
        ClearRules = new Command(ClearRulesAsync, () => CanEdit);
        Retry = new Command(() => LoadAsync(Game));
        DismissNotice = new Command(() => Notice = null);

        Routes.Rows.CollectionChanged += (_, _) =>
        {
            Raise(nameof(State));
            ToggleShownBlocks.Refresh();
        };
    }

    public RouteListViewModel Routes { get; }

    public GamePickerViewModel GamePicker { get; }

    public Command PingAll { get; }

    public Command PingRow { get; }

    public Command ToggleBlock { get; }

    /// <summary>Blocks everything the filter shows, or unblocks it when it is blocked already.</summary>
    public Command ToggleShownBlocks { get; }

    public Command CopyAddresses { get; }

    public Command ClearRules { get; }

    public Command Retry { get; }

    public Command DismissNotice { get; }

    /// <summary>The game whose routes are listed.</summary>
    public SteamGame Game
    {
        get => _game;
        private set
        {
            if (Set(ref _game, value)) Raise(nameof(WindowTitle), nameof(GameDetail));
        }
    }

    public string WindowTitle => $"{Game.Name} - SteamRouteTool";

    /// <summary>The line under the game's name.</summary>
    public string GameDetail
    {
        get
        {
            if (_loadingGame is not null) return $"Loading {_loadingGame.Name}…";

            string appId = $"App ID {Game.AppId}";
            return Routes.Locations.Count == 0
                ? appId
                : $"{appId} · {Count(Routes.Locations.Count, "location")} · {Count(RelayCount, "relay")}";
        }
    }

    public string FirewallHint => _firewall.RulesHint;

    public bool IsLoading => _loadingGame is not null;

    /// <summary>
    /// False while blocking has to wait: during a game switch, while rules are being cleared, and
    /// until it is known what is blocked already.
    /// </summary>
    public bool CanEdit => _locks == 0 && !IsLoading;

    public ListState State =>
        Routes.Rows.Count > 0 ? ListState.Ready
        : IsLoading ? ListState.Loading
        : LoadError is not null ? ListState.Failed
        : ListState.NoMatch;

    /// <summary>Why there is no list at all, or null.</summary>
    public string? LoadError
    {
        get => _loadError;
        private set
        {
            if (Set(ref _loadError, value)) Raise(nameof(State));
        }
    }

    public Notice? Notice
    {
        get => _notice;
        private set => Set(ref _notice, value);
    }

    /// <summary>The result of the last action, such as copying an address.</summary>
    public string Status
    {
        get => _status;
        private set => Set(ref _status, value);
    }

    public bool IsPinging
    {
        get => _isPinging;
        private set
        {
            if (Set(ref _isPinging, value)) PingAll.Refresh();
        }
    }

    /// <summary>How much of the current ping sweep is done, from 0 to 1.</summary>
    public double PingProgress
    {
        get => _pingProgress;
        private set => Set(ref _pingProgress, value);
    }

    public bool IsAnythingBlocked => BlockedRelayCount > 0 || BlockedElsewhere > 0;

    /// <summary>What is blocked right now, in words. Empty while that is not known.</summary>
    public string Summary
    {
        get
        {
            if (Routes.Locations.Count == 0 || _firewallState is null) return "";

            int relays = BlockedRelayCount;
            if (relays == RelayCount) return "Every location is blocked, so the game has no relay left to use";

            string summary = relays == 0
                ? "Nothing is blocked"
                : $"Blocking {Count(relays, "relay")} in {Count(Routes.Locations.Count(l => l.IsBlocked != false), "location")}";
            if (BlockedElsewhere > 0) summary += $", plus {Count(BlockedElsewhere, "location")} from other games";
            if (IsAnythingBlocked && !_firewallState.SurvivesRestart) summary += ", until you restart";
            return summary;
        }
    }

    private int RelayCount => Routes.Locations.Sum(location => location.Relays.Count);

    private int BlockedRelayCount =>
        Routes.Locations.Sum(location => location.Relays.Count(relay => relay.IsBlocked == true));

    /// <summary>Blocked locations that the current game does not list.</summary>
    private int BlockedElsewhere => _firewallState is null || Routes.Locations.Count == 0
        ? 0
        : _firewallState.Blocked.Keys
            .Except(Routes.Locations.Select(location => location.Code), StringComparer.OrdinalIgnoreCase)
            .Count();

    /// <summary>Opens the game from the last session.</summary>
    public Task StartAsync()
    {
        if (_firewall.AccessProblem is string problem)
        {
            Notice = new Notice(IsError: false, "Not running as administrator", problem);
        }

        return LoadAsync(Game);
    }

    /// <summary>Switches to another game, unless its routes are already listed.</summary>
    public Task OpenGameAsync(SteamGame game)
    {
        bool isListed = game == Game && Routes.Locations.Count > 0 && !IsLoading;
        return isListed ? Task.CompletedTask : LoadAsync(game);
    }

    /// <summary>Pings every relay in the list that is not blocked.</summary>
    public async Task PingAllAsync()
    {
        _sweep?.Cancel();
        using var sweep = CancellationTokenSource.CreateLinkedTokenSource(_shutdown.Token);
        _sweep = sweep;

        List<RelayViewModel> relays = OpenRelays(Routes.Shown.SelectMany(location => location.Relays));
        int done = 0;
        PingProgress = 0;
        IsPinging = true;
        try
        {
            await _pings.PingAsync(relays, () => PingProgress = (double)++done / relays.Count, sweep.Token);

            // Sorting only once every reply is in keeps rows from jumping around under the mouse.
            if (Routes.Sort == RouteSort.Ping) Routes.Refresh();
        }
        catch (OperationCanceledException)
        {
            // Another game was opened, or the window is closing.
        }
        finally
        {
            if (_sweep == sweep)
            {
                _sweep = null;
                IsPinging = false;
            }
        }
    }

    public async Task PingRowAsync(RouteRowViewModel row)
    {
        List<RelayViewModel> relays = OpenRelays(row.Relays);
        if (relays.Count == 0)
        {
            Status = "Blocked relays do not answer pings";
            return;
        }

        await PingQuietlyAsync(relays);
    }

    public async Task CopyAsync(RouteRowViewModel row)
    {
        string addresses = string.Join(Environment.NewLine, row.Relays.Select(relay => relay.Address));
        Status = !await _clipboard.TrySetTextAsync(addresses) ? "The clipboard is not available, try again"
            : row.Relays.Count == 1 ? $"Copied {addresses}"
            : $"Copied {row.Relays.Count} addresses";
    }

    /// <summary>Removes every rule this tool created, including those for other games.</summary>
    public async Task ClearRulesAsync()
    {
        await (_saving = ClearAsync(_saving));
        await PingNewlyOpenAsync();
    }

    /// <summary>
    /// Stops pings and downloads. The returned task ends once every edit has reached the
    /// firewall, so the window should stay open until then.
    /// </summary>
    public Task ShutDownAsync()
    {
        _shutdown.Cancel();
        return _saving;
    }

    /// <summary>Reports an error nobody planned for, instead of closing the tool.</summary>
    public void ShowUnexpected(Exception error) =>
        Notice = new Notice(IsError: true, "Something went wrong", error.Message);

    private static List<RelayViewModel> OpenRelays(IEnumerable<RelayViewModel> relays) =>
        relays.Where(relay => relay.IsBlocked == false).ToList();

    /// <summary>
    /// Downloads a game's routes and lists them. Nothing changes on screen until that worked, so
    /// a failed switch leaves the previous game in place.
    /// </summary>
    private async Task LoadAsync(SteamGame game)
    {
        _sweep?.Cancel();
        _load?.Cancel();
        using var load = CancellationTokenSource.CreateLinkedTokenSource(_shutdown.Token);
        _load = load;

        LoadError = null;
        if (Notice is { IsError: true }) Notice = null;
        SetLoading(game);
        try
        {
            IReadOnlyList<RelayLocation> locations = await _directory.GetLocationsAsync(game.AppId, load.Token);

            // Edits that are still being saved belong to the list that is about to go away.
            await _saving;
            load.Token.ThrowIfCancellationRequested();

            Routes.Load(locations);
            Game = game;
            _settings = _settings with { AppId = game.AppId };
            _settingsStore.Save(_settings);
        }
        catch (OperationCanceledException)
        {
            return; // Another game was picked meanwhile, or the window is closing.
        }
        catch (SdrConfigException ex)
        {
            ShowLoadError(game, ex.Message);
            return;
        }
        finally
        {
            if (_load == load)
            {
                _load = null;
                SetLoading(null);
            }
        }

        // The pings do not wait for the firewall, because on Linux that may take a password first.
        await Task.WhenAll(ReadFirewallAsync(), PingAllAsync());
    }

    private void ShowLoadError(SteamGame game, string message)
    {
        if (Routes.Locations.Count > 0)
        {
            Notice = new Notice(IsError: true, $"{game.Name} could not be opened", message);
            return;
        }

        Game = game; // So that trying again asks for the same one.
        LoadError = message;
    }

    /// <summary>Finds out what is blocked and shows it.</summary>
    private async Task ReadFirewallAsync()
    {
        SetLocked(true);
        try
        {
            ShowFirewall(await _firewall.ReadAsync());
        }
        catch (FirewallException ex)
        {
            // Declining the password prompt is a choice, not an error, and can be changed at any time.
            Notice = _firewallNotice = ex.IsAccessDenied
                ? new Notice(IsError: false, "Blocking is locked", $"{ex.Message} Use any switch to try again.")
                : new Notice(
                    IsError: true,
                    $"{_firewall.Name} could not be read",
                    $"The switches below may not match what is really blocked. {ex.Message}");
        }
        finally
        {
            SetLocked(false);
        }
    }

    private async void OnBlocksEdited(IReadOnlyCollection<LocationViewModel> edited)
    {
        _unsaved.UnionWith(edited);
        Status = "";
        RaiseSummaryChanged();

        // A write that is still running picks these edits up when it is done.
        if (!_saving.IsCompleted) return;

        await (_saving = SaveAsync());
        await PingNewlyOpenAsync();
    }

    /// <summary>
    /// Writes edits to the firewall until none are left. Clicks can come in faster than rules are
    /// saved, so edits made during a write are collected and saved together, each location in its
    /// latest state.
    /// </summary>
    private async Task SaveAsync()
    {
        while (_unsaved.Count > 0)
        {
            List<LocationBlock> blocks = _unsaved.Select(location => location.ToBlock()).ToList();
            _unsaved.Clear();
            try
            {
                _firewallState = await _firewall.ApplyAsync(blocks);

                // Newer edits are not in there yet, and must not flip back until they are.
                if (_unsaved.Count == 0) ShowFirewall(_firewallState);
            }
            catch (FirewallException ex)
            {
                await ShowFailedWriteAsync("Your change was not saved", ex);
            }
        }
    }

    private async Task ClearAsync(Task earlierEdits)
    {
        SetLocked(true);
        try
        {
            await earlierEdits;
            ShowFirewall(await _firewall.ClearAsync());
            Status = "All rules removed";
        }
        catch (FirewallException ex)
        {
            await ShowFailedWriteAsync("The rules were not removed", ex);
        }
        finally
        {
            SetLocked(false);
        }
    }

    /// <summary>Puts the switches back to what is really blocked and explains what went wrong.</summary>
    private async Task ShowFailedWriteAsync(string title, FirewallException error)
    {
        try
        {
            // Without access nothing was changed. Reading would only ask for the password again.
            if (!error.IsAccessDenied) _firewallState = await _firewall.ReadAsync();
        }
        catch (FirewallException)
        {
            // Then what was seen last is the best there is.
        }

        ShowSwitches(_firewallState ?? FirewallState.NothingBlocked);
        Notice = new Notice(IsError: true, title, error.Message);
    }

    private void ShowFirewall(FirewallState state)
    {
        // Whatever was wrong with the firewall before may be over.
        if (Notice == _firewallNotice) Notice = null;
        if (!state.IsFirewallOn)
        {
            Notice = _firewallNotice = new Notice(
                IsError: false,
                $"{_firewall.Name} is turned off",
                "Blocked locations can still be reached until you turn it back on.");
        }

        _firewallState = state;
        ShowSwitches(state);
    }

    private void ShowSwitches(FirewallState state)
    {
        _unsaved.Clear();
        Routes.ShowBlocked(state.Blocked);
        RaiseSummaryChanged();
    }

    /// <summary>
    /// Fills in the latency of relays that were just unblocked. They could not be measured
    /// before, because blocked relays do not answer pings.
    /// </summary>
    private Task PingNewlyOpenAsync() => PingQuietlyAsync(
        Routes.Locations.SelectMany(location => location.Relays).Where(relay => relay.NeedsPing).ToList());

    private async Task PingQuietlyAsync(IReadOnlyCollection<RelayViewModel> relays)
    {
        try
        {
            await _pings.PingAsync(relays, onResult: null, _shutdown.Token);
        }
        catch (OperationCanceledException)
        {
            // The window is closing.
        }
    }

    private void SetLoading(SteamGame? game)
    {
        _loadingGame = game;
        Raise(nameof(IsLoading), nameof(State), nameof(GameDetail));
        PingAll.Refresh();
        RaiseCanEditChanged();
    }

    private void SetLocked(bool isLocked)
    {
        _locks += isLocked ? 1 : -1;
        RaiseCanEditChanged();
    }

    private void RaiseCanEditChanged()
    {
        Raise(nameof(CanEdit));
        ToggleBlock.Refresh();
        ToggleShownBlocks.Refresh();
        ClearRules.Refresh();
    }

    private void RaiseSummaryChanged() => Raise(nameof(Summary), nameof(IsAnythingBlocked));
}
