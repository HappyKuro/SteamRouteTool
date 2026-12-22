using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using SteamRouteTool.Models;
using SteamRouteTool.Services;
using SteamRouteTool.Services.Firewall;
using SteamRouteTool.ViewModels;
using Xunit;

namespace SteamRouteTool.Tests;

public class MainViewModelTests
{
    private static readonly SteamGame Rust = SteamGame.FromAppId(252490);

    [Fact]
    public void Starting_lists_the_routes_with_what_is_already_blocked() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a =>
        {
            a.Firewall.Blocked["ams"] = Sample.Addresses("10.0.1.1", "10.0.1.2");
            a.Firewall.Blocked["tyo"] = Sample.Addresses("10.0.2.3");
        });

        Assert.Equal(ListState.Ready, app.Main.State);
        Assert.Equal("Team Fortress 2 - SteamRouteTool", app.Main.WindowTitle);
        Assert.Equal("App ID 440 · 3 locations · 6 relays", app.Main.GameDetail);
        Assert.True(app["ams"].IsBlocked);
        Assert.Null(app["tyo"].IsBlocked);
        Assert.False(app["waw"].IsBlocked);
        Assert.Equal("Blocking 3 relays in 2 locations", app.Main.Summary);
        Assert.Null(app.Main.Notice);
        Assert.Empty(app.Firewall.Writes);
    });

    [Fact]
    public void Starting_opens_the_last_game() => UiThread.Run(async () =>
    {
        var app = new TestApp(new Settings { AppId = Rust.AppId });
        app.Directory.Games[Rust.AppId] = () => Task.FromResult(Sample.Locations);

        await app.Main.StartAsync();

        Assert.Equal([Rust.AppId], app.Directory.Requests);
        Assert.Equal(Rust, app.Main.Game);
    });

    [Fact]
    public void A_failed_start_can_be_retried_with_the_same_game() => UiThread.Run(async () =>
    {
        var app = new TestApp();
        var working = app.Directory.Games[440];
        app.Directory.Games.Remove(440);

        await app.Main.StartAsync();
        Assert.Equal(ListState.Failed, app.Main.State);
        Assert.NotNull(app.Main.LoadError);
        Assert.False(app.Main.PingAll.CanExecute(null));
        Assert.True(app.Main.ClearRules.CanExecute(null)); // Works without Steam.

        // Picking the same game again must not count as "already open".
        app.Directory.Games[440] = working;
        await app.Main.OpenGameAsync(app.Main.Game);
        Assert.Equal(ListState.Ready, app.Main.State);
        Assert.Null(app.Main.LoadError);
    });

    [Fact]
    public void A_failed_switch_keeps_the_open_game() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();

        await app.Main.OpenGameAsync(Rust);

        Assert.Equal(440, app.Main.Game.AppId);
        Assert.Equal(440, app.SettingsStore.Saved!.AppId);
        Assert.Equal(ListState.Ready, app.Main.State);
        Assert.True(app.Main.CanEdit);
        Assert.True(app.Main.Notice!.IsError);
        Assert.Contains("Rust", app.Main.Notice.Title);

        // The message goes away once a switch works.
        app.Directory.Games[Rust.AppId] = () => Task.FromResult(Sample.Locations);
        await app.Main.OpenGameAsync(Rust);
        Assert.Null(app.Main.Notice);
        Assert.Equal(Rust, app.Main.Game);
    });

    [Fact]
    public void Opening_the_open_game_does_nothing() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();

        await app.Main.OpenGameAsync(app.Main.Game);

        Assert.Single(app.Directory.Requests);
    });

    [Fact]
    public void The_game_picked_last_wins() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        var slow = new TaskCompletionSource<IReadOnlyList<RelayLocation>>();
        app.Directory.Games[Rust.AppId] = () => slow.Task;
        app.Directory.Games[570] = () => Task.FromResult<IReadOnlyList<RelayLocation>>([Sample.Tokyo]);

        Task first = app.Main.OpenGameAsync(Rust);
        Assert.False(app.Main.CanEdit);
        Assert.Equal("Loading Rust…", app.Main.GameDetail);

        await app.Main.OpenGameAsync(SteamGame.FromAppId(570));
        slow.SetResult(Sample.Locations); // Arrives too late.
        await first;

        Assert.Equal(570, app.Main.Game.AppId);
        Assert.Equal(570, app.SettingsStore.Saved!.AppId);
        Assert.Single(app.Main.Routes.Rows);
        Assert.True(app.Main.CanEdit);
    });

    [Fact]
    public void Blocking_is_saved_right_away() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();

        app["tyo"].IsBlocked = true;
        await UiThread.Settle();
        app["tyo"].Relays[0].IsBlocked = false;
        await UiThread.Settle();

        Assert.Equal(["tyo:3", "tyo:2"], app.Firewall.Writes);
        Assert.Equal("Blocking 2 relays in 1 location", app.Main.Summary);
        Assert.True(app.Main.IsAnythingBlocked);
    });

    [Fact]
    public void Quick_edits_end_up_in_their_latest_state() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        app.Firewall.WriteGate = new TaskCompletionSource();

        app["ams"].IsBlocked = true; // Being written now...
        app["ams"].IsBlocked = false; // ...while all of these come in.
        app["tyo"].IsBlocked = true;
        app["tyo"].Relays[0].IsBlocked = false;
        app["waw"].IsBlocked = true;
        app["waw"].IsBlocked = false;
        app.Firewall.WriteGate.SetResult();
        await UiThread.Settle();

        Assert.Equal(["ams:2", "ams:0 tyo:2 waw:0"], app.Firewall.Writes);
        Assert.Empty(app.Firewall.Blocked["ams"]);
        Assert.Equal(Sample.Addresses("10.0.2.2", "10.0.2.3"), app.Firewall.Blocked["tyo"]);
    });

    [Fact]
    public void A_refused_change_is_undone_and_explained() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Firewall.Blocked["waw"] = Sample.Addresses("10.0.3.1"));
        app.Firewall.WriteError = new FirewallException("Needs administrator rights.");

        app["ams"].IsBlocked = true;
        app["waw"].IsBlocked = false;
        await UiThread.Settle();

        Assert.False(app["ams"].IsBlocked);
        Assert.True(app["waw"].IsBlocked);
        Assert.Equal("Blocking 1 relay in 1 location", app.Main.Summary);
        Assert.True(app.Main.Notice!.IsError);
        Assert.Equal("Needs administrator rights.", app.Main.Notice.Message);

        app.Main.DismissNotice.Execute(null);
        Assert.Null(app.Main.Notice);

        // The next change works again.
        app.Firewall.WriteError = null;
        app["ams"].IsBlocked = true;
        await UiThread.Settle();
        Assert.Equal(2, app.Firewall.Blocked["ams"].Count);
    });

    [Fact]
    public void Switching_games_saves_pending_edits_first() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        app.Directory.Games[Rust.AppId] = () => Task.FromResult(Sample.Locations);
        app.Firewall.WriteGate = new TaskCompletionSource();

        app["ams"].IsBlocked = true;
        Task opening = app.Main.OpenGameAsync(Rust);
        await UiThread.Settle();
        Assert.True(app.Main.IsLoading); // Waiting for the edit.

        app.Firewall.WriteGate.SetResult();
        await opening;
        Assert.True(app["ams"].IsBlocked);
    });

    [Fact]
    public void Blocks_from_other_games_are_mentioned() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Firewall.Blocked["pvgm"] = Sample.Addresses("10.0.8.1"));

        Assert.Equal("Nothing is blocked, plus 1 location from other games", app.Main.Summary);
        Assert.True(app.Main.IsAnythingBlocked);
    });

    [Fact]
    public void Blocking_everything_comes_with_a_warning() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();

        app.Main.Routes.ToggleShown();
        await UiThread.Settle();

        Assert.Equal(["ams:2 tyo:3 waw:1"], app.Firewall.Writes);
        Assert.Contains("no relay left", app.Main.Summary);
    });

    [Fact]
    public void Clearing_removes_all_rules() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a =>
        {
            a.Firewall.Blocked["ams"] = Sample.Addresses("10.0.1.1");
            a.Firewall.Blocked["pvgm"] = Sample.Addresses("10.0.8.1");
        });

        await app.Main.ClearRulesAsync();

        Assert.Empty(app.Firewall.Blocked);
        Assert.False(app["ams"].IsBlocked);
        Assert.Equal("Nothing is blocked", app.Main.Summary);
        Assert.Equal("All rules removed", app.Main.Status);
        Assert.True(app.Main.CanEdit);
    });

    [Fact]
    public void Clearing_can_fail_too() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Firewall.Blocked["ams"] = Sample.Addresses("10.0.1.1"));
        app.Firewall.WriteError = new FirewallException("No.");

        await app.Main.ClearRulesAsync();

        Assert.Null(app["ams"].IsBlocked);
        Assert.True(app.Main.Notice!.IsError);
        Assert.True(app.Main.CanEdit);
    });

    [Fact]
    public void Blocked_relays_are_not_pinged_until_they_are_open_again() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Firewall.Blocked["ams"] = Sample.Addresses("10.0.1.1", "10.0.1.2"));
        Assert.Equal(["10.0.2.1", "10.0.2.2", "10.0.2.3", "10.0.3.1"], app.Pinger.Pinged.OrderBy(address => address));

        app.Pinger.Pinged.Clear();
        await app.Main.PingRowAsync(app["ams"]);
        Assert.Empty(app.Pinger.Pinged);
        Assert.Contains("do not answer", app.Main.Status);

        app["ams"].IsBlocked = false;
        await UiThread.Settle();
        Assert.Equal(["10.0.1.1", "10.0.1.2"], app.Pinger.Pinged);
        Assert.Equal("30 ms", app["ams"].LatencyText);
    });

    [Fact]
    public void Blocking_keeps_the_last_known_latency() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        app.Pinger.Latencies["10.0.3.1"] = null;
        app.Pinger.Gate = new TaskCompletionSource();

        // Blocked while a ping is on its way, so no reply comes back.
        Task pinging = app.Main.PingRowAsync(app["waw"]);
        app["waw"].IsBlocked = true;
        app.Pinger.Gate.SetResult();
        await pinging;

        Assert.Equal("30 ms", app["waw"].LatencyText);
    });

    [Fact]
    public void Pinging_all_covers_what_the_filter_shows_and_reports_progress() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        app.Pinger.Pinged.Clear();
        app.Pinger.Gate = new TaskCompletionSource();
        app.Main.Routes.Filter = "tokyo";

        Task sweep = app.Main.PingAllAsync();
        Assert.True(app.Main.IsPinging);
        Assert.False(app.Main.PingAll.CanExecute(null));
        Assert.Equal(0, app.Main.PingProgress);

        app.Pinger.Gate.SetResult();
        await sweep;
        Assert.Equal(["10.0.2.1", "10.0.2.2", "10.0.2.3"], app.Pinger.Pinged);
        Assert.Equal(1, app.Main.PingProgress);
        Assert.False(app.Main.IsPinging);
        Assert.True(app.Main.PingAll.CanExecute(null));
    });

    [Fact]
    public void No_more_pings_are_sent_at_once_than_configured() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Directory.Games[440] = () => Task.FromResult<IReadOnlyList<RelayLocation>>(
            [Sample.Location("big", "Big", Enumerable.Range(1, 40).Select(i => $"10.0.7.{i}").ToArray())]));
        app.Pinger.Pinged.Clear();
        app.Pinger.Gate = new TaskCompletionSource();

        Task sweep = app.Main.PingAllAsync();
        Assert.Equal(new Settings().MaxConcurrentPings, app.Pinger.Pinged.Count);

        app.Pinger.Gate.SetResult();
        await sweep;
        Assert.Equal(40, app.Pinger.Pinged.Count);
    });

    [Fact]
    public void Rows_are_sorted_by_ping_once_every_reply_is_in() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        app.Main.Routes.SortBy(RouteSort.Ping);
        foreach (string address in new[] { "10.0.1.1", "10.0.1.2" }) app.Pinger.Latencies[address] = 90;
        foreach (string address in new[] { "10.0.2.1", "10.0.2.2", "10.0.2.3" }) app.Pinger.Latencies[address] = 60;

        await app.Main.PingAllAsync();

        Assert.Equal(["waw", "tyo", "ams"], app.Main.Routes.Shown.Select(location => location.Code));
    });

    [Fact]
    public void A_ping_cut_short_by_a_game_switch_is_not_a_missing_reply() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        app.Directory.Games.Remove(Rust.AppId);
        app.Pinger.Gate = new TaskCompletionSource();
        Task sweep = app.Main.PingAllAsync();

        await app.Main.OpenGameAsync(Rust); // Stops the pings, then fails.
        app.Pinger.Gate.SetResult();
        await sweep;

        Assert.All(app.Main.Routes.Locations, location => Assert.Equal("30 ms", location.LatencyText));
        Assert.All(app.Main.Routes.Locations, location => Assert.False(location.IsPinging));
        Assert.False(app.Main.IsPinging);
    });

    [Fact]
    public void Problems_with_the_firewall_are_shown() => UiThread.Run(async () =>
    {
        TestApp off = await TestApp.StartAsync(a => a.Firewall.IsFirewallOn = false);
        Assert.Contains("turned off", off.Main.Notice!.Title);
        off.Firewall.IsFirewallOn = true;
        off["ams"].IsBlocked = true;
        await UiThread.Settle();
        Assert.Null(off.Main.Notice);
        Assert.Equal(3, off.Main.Routes.Rows.Count);

        TestApp limited = await TestApp.StartAsync(a => a.Firewall.AccessProblem = "Start it differently.");
        Assert.Equal("Start it differently.", limited.Main.Notice!.Message);
    });

    [Fact]
    public void An_unreadable_firewall_is_explained_until_it_works() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a =>
        {
            a.Firewall.Blocked["tyo"] = Sample.Addresses("10.0.2.1");
            a.Firewall.ReadError = new FirewallException("Service stopped.");
        });
        Assert.Contains("Service stopped.", app.Main.Notice!.Message);
        Assert.Equal(3, app.Main.Routes.Rows.Count);
        Assert.False(app["tyo"].IsBlocked); // Not known yet.
        Assert.Equal("", app.Main.Summary); // So nothing is claimed about it either.

        // The first change that works also shows what was blocked all along.
        app["ams"].IsBlocked = true;
        await UiThread.Settle();
        Assert.Null(app.Main.Notice);
        Assert.Null(app["tyo"].IsBlocked);
        Assert.True(app["ams"].IsBlocked);
    });

    [Fact]
    public void Declining_the_password_prompt_is_not_an_error() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a =>
            a.Firewall.ReadError = new FirewallException("Needs your password.") { IsAccessDenied = true });

        Assert.False(app.Main.Notice!.IsError);
        Assert.Equal("Blocking is locked", app.Main.Notice.Title);
        Assert.StartsWith("Needs your password.", app.Main.Notice.Message);
        Assert.True(app.Main.CanEdit); // A click on a switch asks again.

        app["ams"].IsBlocked = true;
        await UiThread.Settle();
        Assert.Null(app.Main.Notice);
        Assert.True(app["ams"].IsBlocked);
    });

    [Fact]
    public void Routes_are_listed_and_pinged_while_the_password_is_asked_for() => UiThread.Run(async () =>
    {
        var app = new TestApp();
        app.Firewall.Blocked["ams"] = Sample.Addresses("10.0.1.1", "10.0.1.2");
        app.Firewall.ReadGate = new TaskCompletionSource();
        app.Pinger.Latencies["10.0.1.1"] = app.Pinger.Latencies["10.0.1.2"] = null; // Blocked, so silent.

        Task starting = app.Main.StartAsync();
        await UiThread.Settle();
        Assert.Equal(ListState.Ready, app.Main.State);
        Assert.Equal("30 ms", app["tyo"].LatencyText);
        Assert.Equal("", app.Main.Summary);
        Assert.False(app.Main.CanEdit);
        Assert.False(app.Main.ToggleBlock.CanExecute(null));
        Assert.False(app.Main.ToggleShownBlocks.CanExecute(null));
        Assert.False(app.Main.ClearRules.CanExecute(null));

        app.Firewall.ReadGate.SetResult();
        await starting;
        Assert.True(app.Main.CanEdit);
        Assert.True(app["ams"].IsBlocked);
        Assert.Equal("—", app["ams"].LatencyText);

        // The missing reply came from the block, so opening the location measures it again.
        app.Pinger.Latencies.Clear();
        app["ams"].IsBlocked = false;
        await UiThread.Settle();
        Assert.Equal("30 ms", app["ams"].LatencyText);
    });

    [Fact]
    public void A_cancelled_password_prompt_does_not_come_back_by_itself() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Firewall.Blocked["waw"] = Sample.Addresses("10.0.3.1"));
        app.Firewall.WriteError = new FirewallException("Needs your password.") { IsAccessDenied = true };

        app["ams"].IsBlocked = true;
        await UiThread.Settle();

        Assert.Equal(1, app.Firewall.Reads); // Only the one at the start. Another would ask again.
        Assert.False(app["ams"].IsBlocked);
        Assert.True(app["waw"].IsBlocked);
        Assert.Equal("Needs your password.", app.Main.Notice!.Message);
    });

    [Fact]
    public void Blocks_that_end_with_a_restart_are_marked() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync(a => a.Firewall.SurvivesRestart = false);
        Assert.Equal("Nothing is blocked", app.Main.Summary);

        app["waw"].IsBlocked = true;
        await UiThread.Settle();
        Assert.Equal("Blocking 1 relay in 1 location, until you restart", app.Main.Summary);
    });

    [Fact]
    public void Addresses_can_be_copied() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();

        await app.Main.CopyAsync(app["ams"]);
        Assert.Equal("10.0.1.1" + Environment.NewLine + "10.0.1.2", app.Clipboard.Text);
        Assert.Equal("Copied 2 addresses", app.Main.Status);

        await app.Main.CopyAsync(app["ams"].Relays[1]);
        Assert.Equal("10.0.1.2", app.Clipboard.Text);
        Assert.Equal("Copied 10.0.1.2", app.Main.Status);

        app.Clipboard.IsBusy = true;
        await app.Main.CopyAsync(app["ams"]);
        Assert.Contains("clipboard", app.Main.Status);
    });

    [Fact]
    public void Shutting_down_waits_for_the_last_edit() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        Assert.True(app.Main.ShutDownAsync().IsCompleted); // Nothing to wait for.

        app = await TestApp.StartAsync();
        app.Firewall.WriteGate = new TaskCompletionSource();
        app["ams"].IsBlocked = true;
        app["tyo"].IsBlocked = true;

        Task saved = app.Main.ShutDownAsync();
        await UiThread.Settle();
        Assert.False(saved.IsCompleted);

        app.Firewall.WriteGate.SetResult();
        await saved;
        Assert.Equal(["ams:2", "tyo:3"], app.Firewall.Writes);
    });

    [Fact]
    public void The_picker_opens_known_games_app_ids_and_store_links() => UiThread.Run(async () =>
    {
        TestApp app = await TestApp.StartAsync();
        GamePickerViewModel picker = app.Main.GamePicker;
        foreach (int appId in new[] { 252490, 12345, 570 }) app.Directory.Games[appId] = () => Task.FromResult(Sample.Locations);

        picker.IsOpen = true;
        Assert.Equal(["Team Fortress 2"], picker.Choices.Where(choice => choice.IsCurrent).Select(choice => choice.Game.Name));
        picker.Choose.Execute(picker.Choices.Single(choice => choice.Game == Rust));
        await UiThread.Settle();
        Assert.False(picker.IsOpen);
        Assert.Equal(Rust, app.Main.Game);

        picker.IsOpen = true;
        picker.AppIdText = "rust";
        await picker.ChooseAppIdAsync();
        Assert.True(picker.IsOpen);
        Assert.NotNull(picker.Error);

        picker.AppIdText = "12345"; // Typing clears the error.
        Assert.Null(picker.Error);
        await picker.ChooseAppIdAsync();
        Assert.Equal("App 12345", app.Main.Game.Name);

        // A game that is not on the list is added while it is open.
        picker.IsOpen = true;
        Assert.Equal("", picker.AppIdText);
        Assert.Equal("App 12345", picker.Choices.Last(choice => choice.IsCurrent).Game.Name);

        picker.AppIdText = "https://store.steampowered.com/app/570/Dota_2/";
        await picker.ChooseAppIdAsync();
        Assert.Equal("Dota 2", app.Main.Game.Name);
    });
}
