using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Linq;
using SteamRouteTool.Models;
using SteamRouteTool.ViewModels;
using Xunit;

namespace SteamRouteTool.Tests;

public class RouteListTests
{
    private readonly RouteListViewModel _list = new(new LatencyScale(50, 100));

    public RouteListTests()
    {
        _list.Load(Sample.Locations);
    }

    [Fact]
    public void Locations_start_collapsed_and_sorted_by_name()
    {
        Assert.Equal(["ams", "tyo", "waw"], ShownCodes());
        Assert.All(_list.Rows, row => Assert.IsType<LocationViewModel>(row));
    }

    [Fact]
    public void Names_are_split_for_display()
    {
        Assert.Equal(("Amsterdam", "Netherlands · 2 relays"), (Find("ams").City, Find("ams").Detail));
        Assert.Equal(("Warsaw", "Poland · 1 relay"), (Find("waw").City, Find("waw").Detail));

        _list.Load([Sample.Location("sgp", "Singapore", "10.0.9.1")]);
        Assert.Equal(("Singapore", "1 relay"), (Find("sgp").City, Find("sgp").Detail));
    }

    [Theory]
    [InlineData("amster", "ams")] // name
    [InlineData("JAPAN", "tyo")] // part in brackets, any case
    [InlineData("waw", "waw")] // Valve's code
    [InlineData("10.0.2.3", "tyo")] // relay address
    [InlineData("  ams  ", "ams")] // stray spaces
    [InlineData("10.0.", "ams,tyo,waw")]
    [InlineData("nowhere", "")]
    [InlineData("", "ams,tyo,waw")]
    public void The_filter_matches_names_codes_and_addresses(string filter, string expected)
    {
        _list.Filter = filter;

        Assert.Equal(expected, string.Join(",", ShownCodes()));
    }

    [Fact]
    public void Opening_another_game_clears_the_filter()
    {
        _list.Filter = "ams";
        _list.Load(Sample.Locations);

        Assert.Equal("", _list.Filter);
        Assert.Equal(3, _list.Rows.Count);
    }

    [Fact]
    public void Expanding_shows_the_relays_below_their_location()
    {
        _list.ToggleExpanded(Find("ams"));

        Assert.Equal(5, _list.Rows.Count);
        Assert.Equal(Find("ams").Relays, _list.Rows.Skip(1).Take(2));

        _list.ToggleExpanded(Find("ams"));
        Assert.Equal(3, _list.Rows.Count);

        // Warsaw has a single relay, so there is nothing to expand.
        _list.ToggleExpanded(Find("waw"));
        Assert.Equal(3, _list.Rows.Count);
    }

    [Fact]
    public void Sorting_by_ping_keeps_unmeasured_locations_last_in_both_directions()
    {
        SetLatency("waw", 20);
        SetLatency("tyo", 250);

        _list.SortBy(RouteSort.Ping);
        Assert.Equal(["waw", "tyo", "ams"], ShownCodes());

        _list.SortBy(RouteSort.Ping);
        Assert.True(_list.IsDescending);
        Assert.Equal(["tyo", "waw", "ams"], ShownCodes());

        _list.SortBy(RouteSort.Location);
        Assert.False(_list.IsDescending);
        Assert.Equal(["ams", "tyo", "waw"], ShownCodes());
    }

    [Fact]
    public void A_location_shows_its_fastest_open_relay()
    {
        LocationViewModel amsterdam = Find("ams");
        amsterdam.Relays[0].SetLatency(10);
        amsterdam.Relays[1].SetLatency(40);
        Assert.Equal("10 ms", amsterdam.LatencyText);

        amsterdam.Relays[0].ShowBlocked(true);
        Assert.Equal("40 ms", amsterdam.LatencyText);

        amsterdam.Relays[1].ShowBlocked(true);
        Assert.Equal("10 ms", amsterdam.LatencyText);
    }

    [Fact]
    public void Latency_is_described_in_words_when_there_is_no_number()
    {
        LocationViewModel warsaw = Find("waw");
        Assert.Equal("—", warsaw.LatencyText);

        warsaw.Relays[0].BeginPing();
        Assert.Equal("…", warsaw.LatencyText);

        warsaw.Relays[0].SetLatency(null);
        warsaw.Relays[0].EndPing();
        Assert.Equal("no reply", warsaw.LatencyText);

        // Blocked relays never reply, so that says nothing about the route.
        warsaw.ShowBlocked(true);
        Assert.Equal("—", warsaw.LatencyText);
    }

    [Fact]
    public void A_location_is_mixed_when_only_some_relays_are_blocked()
    {
        LocationViewModel tokyo = Find("tyo");
        Assert.Equal((false, "", "Block"), (tokyo.IsBlocked, tokyo.BlockLabel, tokyo.ToggleLabel));

        tokyo.Relays[1].IsBlocked = true;
        Assert.Equal((null, "1 of 3", "Unblock"), (tokyo.IsBlocked, tokyo.BlockLabel, tokyo.ToggleLabel));

        tokyo.ToggleBlocked();
        Assert.False(tokyo.IsBlocked);

        tokyo.ToggleBlocked();
        Assert.Equal((true, "Blocked", "Unblock"), (tokyo.IsBlocked, tokyo.BlockLabel, tokyo.ToggleLabel));
    }

    [Fact]
    public void Block_all_covers_only_what_the_filter_shows()
    {
        var edits = new List<string>();
        _list.BlocksEdited += edited => edits.Add(string.Join(",", edited.Select(location => location.Code)));

        _list.Filter = "10.0.2";
        Assert.Equal("Block shown", _list.ToggleShownLabel);
        _list.ToggleShown();

        Assert.True(Find("tyo").IsBlocked);
        Assert.False(Find("ams").IsBlocked);
        Assert.Equal("Unblock shown", _list.ToggleShownLabel);

        // Tokyo is blocked already, so only the other two change.
        _list.Filter = "";
        Assert.Equal("Block all", _list.ToggleShownLabel);
        _list.ToggleShown();
        Assert.Equal("Unblock all", _list.ToggleShownLabel);

        _list.ToggleShown();
        Assert.All(_list.Locations, location => Assert.False(location.IsBlocked));
        Assert.Equal(["tyo", "ams,waw", "ams,tyo,waw"], edits);
    }

    [Fact]
    public void Showing_the_firewall_state_is_not_an_edit()
    {
        int edits = 0;
        _list.BlocksEdited += _ => edits++;

        _list.ShowBlocked(new Dictionary<string, IReadOnlyCollection<System.Net.IPAddress>>
        {
            ["ams"] = Sample.Addresses("10.0.1.1", "10.9.9.9"), // the second is no longer listed by Steam
        });

        Assert.Null(Find("ams").IsBlocked);
        Assert.True(Find("ams").Relays[0].IsBlocked);
        Assert.Equal(0, edits);
    }

    [Fact]
    public void Arrow_keys_walk_through_the_tree()
    {
        LocationViewModel amsterdam = Find("ams");
        _list.SelectedRow = amsterdam;

        _list.StepIn(); // opens
        Assert.True(amsterdam.IsExpanded);
        Assert.Same(amsterdam, _list.SelectedRow);

        _list.StepIn(); // enters
        Assert.Same(amsterdam.Relays[0], _list.SelectedRow);

        _list.StepOut(); // back to the location
        Assert.Same(amsterdam, _list.SelectedRow);

        _list.StepOut(); // closes
        Assert.False(amsterdam.IsExpanded);
    }

    [Fact]
    public void Collapsing_moves_the_selection_to_the_location()
    {
        LocationViewModel amsterdam = Find("ams");
        _list.ToggleExpanded(amsterdam);
        _list.SelectedRow = amsterdam.Relays[1];

        _list.ToggleExpanded(amsterdam);

        Assert.Same(amsterdam, _list.SelectedRow);
    }

    [Theory]
    [InlineData("abc", "abc")]
    [InlineData("abc", "cba")]
    [InlineData("abc", "")]
    [InlineData("", "abc")]
    [InlineData("abcdef", "fxbday")]
    [InlineData("abc", "xyz")]
    public void Lists_change_in_place(string before, string after)
    {
        // One object per letter, as rows are compared by identity.
        Dictionary<char, string> rows = (before + after).Distinct().ToDictionary(letter => letter, letter => letter.ToString());
        var items = new ObservableCollection<string>(before.Select(letter => rows[letter]));
        var changes = new List<NotifyCollectionChangedAction>();
        items.CollectionChanged += (_, e) => changes.Add(e.Action);

        items.ChangeTo(after.Select(letter => rows[letter]).ToList());

        Assert.Equal(after, string.Concat(items));
        Assert.DoesNotContain(NotifyCollectionChangedAction.Reset, changes);
        if (before == after) Assert.Empty(changes);
    }

    private IEnumerable<string> ShownCodes() => _list.Shown.Select(location => location.Code);

    private LocationViewModel Find(string code) => _list.Locations.Single(location => location.Code == code);

    private void SetLatency(string code, int milliseconds) => Find(code).Relays[0].SetLatency(milliseconds);
}
