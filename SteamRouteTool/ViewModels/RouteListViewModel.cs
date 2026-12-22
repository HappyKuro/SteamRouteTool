using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Net;
using SteamRouteTool.Models;

namespace SteamRouteTool.ViewModels;

internal enum RouteSort
{
    Location,
    Ping,
}

/// <summary>
/// The route list. Turns the locations and relays of a game into the flat list of rows on
/// screen, according to the filter, the sort order and which locations are expanded.
/// </summary>
internal sealed class RouteListViewModel : ObservableObject
{
    private readonly LatencyScale _scale;
    private string _filter = "";
    private RouteRowViewModel? _selectedRow;

    public RouteListViewModel(LatencyScale scale)
    {
        _scale = scale;
        SortByLocation = new Command(() => SortBy(RouteSort.Location));
        SortByPing = new Command(() => SortBy(RouteSort.Ping));
        ClearFilter = new Command(() => Filter = "");
    }

    /// <summary>Raised when the user changes what is blocked, with the locations affected.</summary>
    public event Action<IReadOnlyCollection<LocationViewModel>>? BlocksEdited;

    /// <summary>The rows on screen: each location, followed by its relays when it is expanded.</summary>
    public ObservableCollection<RouteRowViewModel> Rows { get; } = [];

    /// <summary>Every location of the current game, whether or not it matches the filter.</summary>
    public IReadOnlyList<LocationViewModel> Locations { get; private set; } = [];

    /// <summary>The locations that match the filter, in the order they are listed.</summary>
    public IReadOnlyList<LocationViewModel> Shown { get; private set; } = [];

    public Command SortByLocation { get; }

    public Command SortByPing { get; }

    public Command ClearFilter { get; }

    public RouteSort Sort { get; private set; }

    public bool IsDescending { get; private set; }

    /// <summary>Matched against location names, Valve's location codes and relay addresses.</summary>
    public string Filter
    {
        get => _filter;
        set
        {
            if (!Set(ref _filter, value)) return;

            Raise(nameof(NoMatchText));
            Refresh();
        }
    }

    public RouteRowViewModel? SelectedRow
    {
        get => _selectedRow;
        set => Set(ref _selectedRow, value);
    }

    /// <summary>Names what <see cref="ToggleShown"/> would do.</summary>
    public string ToggleShownLabel =>
        (AllShownAreBlocked ? "Unblock" : "Block") + (FilterText.Length == 0 ? " all" : " shown");

    public string NoMatchText => $"No location matches \"{FilterText}\"";

    private string FilterText => _filter.Trim();

    private bool AllShownAreBlocked => Shown.Count > 0 && Shown.All(location => location.IsBlocked == true);

    /// <summary>Replaces the list with another game's locations.</summary>
    public void Load(IEnumerable<RelayLocation> locations)
    {
        Locations = locations
            .Select(location => new LocationViewModel(location, _scale, edited => RaiseEdited([edited])))
            .ToList();

        // A filter meant for the previous game would only hide things here.
        Set(ref _filter, "", nameof(Filter));
        SelectedRow = null;
        Refresh();
    }

    /// <summary>Shows which relays the firewall blocks, by location code.</summary>
    public void ShowBlocked(IReadOnlyDictionary<string, IReadOnlyCollection<IPAddress>> blocked)
    {
        foreach (LocationViewModel location in Locations)
        {
            blocked.TryGetValue(location.Code, out IReadOnlyCollection<IPAddress>? addresses);
            foreach (RelayViewModel relay in location.Relays)
            {
                relay.ShowBlocked(addresses is not null && addresses.Contains(relay.Address));
            }
        }

        Raise(nameof(ToggleShownLabel));
    }

    /// <summary>Applies the filter, sort order and expanded locations to the rows on screen.</summary>
    public void Refresh()
    {
        Shown = Locations
            .Where(location => location.Matches(FilterText))
            .OrderBy(location => location, Comparer<LocationViewModel>.Create(Compare))
            .ToList();

        Rows.ChangeTo(Shown.SelectMany(RowsOf).ToList());

        Raise(nameof(ToggleShownLabel));
    }

    public void SortBy(RouteSort sort)
    {
        IsDescending = Sort == sort && !IsDescending;
        Sort = sort;
        Raise(nameof(Sort), nameof(IsDescending));
        Refresh();
    }

    /// <summary>Blocks every location that matches the filter, or unblocks them if they all already are.</summary>
    public void ToggleShown()
    {
        bool block = !AllShownAreBlocked;
        List<LocationViewModel> edited = Shown.Where(location => location.IsBlocked != block).ToList();
        foreach (LocationViewModel location in edited) location.ShowBlocked(block);

        RaiseEdited(edited);
    }

    public void ToggleExpanded(RouteRowViewModel row)
    {
        if (row is LocationViewModel location) SetExpanded(location, !location.IsExpanded);
    }

    /// <summary>The right arrow key: opens a location, or enters it when it is already open.</summary>
    public void StepIn()
    {
        if (SelectedRow is not LocationViewModel { CanExpand: true } location) return;

        if (location.IsExpanded) SelectedRow = location.Relays[0];
        else SetExpanded(location, true);
    }

    /// <summary>The left arrow key: goes from a relay to its location, or closes a location.</summary>
    public void StepOut()
    {
        if (SelectedRow is RelayViewModel relay) SelectedRow = relay.Location;
        else if (SelectedRow is LocationViewModel location) SetExpanded(location, false);
    }

    private static IEnumerable<RouteRowViewModel> RowsOf(LocationViewModel location) =>
        location.IsExpanded ? [location, .. location.Relays] : [location];

    private void SetExpanded(LocationViewModel location, bool isExpanded)
    {
        // Collapsing hides the relays, so keep the selection on something visible.
        if (!isExpanded && SelectedRow is RelayViewModel relay && relay.Location == location) SelectedRow = location;

        location.IsExpanded = isExpanded;
        Refresh();
    }

    private void RaiseEdited(IReadOnlyCollection<LocationViewModel> edited)
    {
        Raise(nameof(ToggleShownLabel));
        BlocksEdited?.Invoke(edited);
    }

    private int Compare(LocationViewModel a, LocationViewModel b)
    {
        int byName = string.Compare(a.Name, b.Name, StringComparison.CurrentCultureIgnoreCase);
        if (Sort == RouteSort.Location) return IsDescending ? -byName : byName;

        // Locations without a reading stay at the bottom in either direction.
        if (a.LatencyMs is null || b.LatencyMs is null)
        {
            int missing = (a.LatencyMs is null).CompareTo(b.LatencyMs is null);
            return missing != 0 ? missing : byName;
        }

        int byPing = a.LatencyMs.Value.CompareTo(b.LatencyMs.Value);
        if (byPing == 0) return byName;
        return IsDescending ? -byPing : byPing;
    }
}
