using System;
using System.ComponentModel;
using System.Linq;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.VisualTree;
using SteamRouteTool.ViewModels;

namespace SteamRouteTool.Views;

/// <summary>
/// The main window. The view model decides what happens; this only turns mouse and keyboard input
/// into calls to it and moves the focus along.
/// </summary>
internal partial class MainWindow : Window
{
    /// <summary>How long closing waits for the firewall before giving up on it.</summary>
    private static readonly TimeSpan SaveTimeout = TimeSpan.FromSeconds(10);

    private readonly MainViewModel _viewModel = null!;
    private Key _heldKey;
    private bool _isWaitingToClose;
    private bool _canClose;

    /// <summary>Only for the XAML previewer.</summary>
    public MainWindow()
    {
        InitializeComponent();
        VersionText.Text = $"Version {AppInfo.Version}, created by Froody";

        // Handled before the controls see them, because those have uses of their own for some keys.
        RouteList.AddHandler(KeyDownEvent, OnListKeyDown, RoutingStrategies.Tunnel);
        RouteList.AddHandler(KeyUpEvent, (_, _) => _heldKey = Key.None, RoutingStrategies.Tunnel);
        RouteList.AddHandler(PointerPressedEvent, OnListPressed, RoutingStrategies.Tunnel);
        RouteList.AddHandler(TappedEvent, OnListTapped);
        RouteList.AddHandler(ContextRequestedEvent, OnListContextRequested, RoutingStrategies.Tunnel);
        FilterBox.AddHandler(KeyDownEvent, OnFilterKeyDown, RoutingStrategies.Tunnel);

        Opened += (_, _) => TitleBar.Match(this);
        ActualThemeVariantChanged += (_, _) => TitleBar.Match(this);

        // A password prompt that opens while a key is down also gets to see it released.
        Deactivated += (_, _) => _heldKey = Key.None;
    }

    public MainWindow(MainViewModel viewModel)
        : this()
    {
        _viewModel = viewModel;
        DataContext = viewModel;
        viewModel.GamePicker.PropertyChanged += OnGamePickerChanged;
    }

    private RouteListViewModel Routes => _viewModel.Routes;

    protected override void OnKeyDown(KeyEventArgs e)
    {
        if (e is { Key: Key.F, KeyModifiers: KeyModifiers.Control })
        {
            FilterBox.Focus();
            FilterBox.SelectAll();
            e.Handled = true;
        }

        base.OnKeyDown(e);
    }

    /// <summary>
    /// Waits for edits that are still being saved. Ending the program in the middle of one could
    /// leave a location with only some of its rules.
    /// </summary>
    protected override async void OnClosing(WindowClosingEventArgs e)
    {
        base.OnClosing(e);
        if (e.Cancel || _canClose) return;

        Task saving = _viewModel.ShutDownAsync();
        if (saving.IsCompleted) return;

        e.Cancel = true;
        if (_isWaitingToClose) return;

        _isWaitingToClose = true;
        IsEnabled = false;
        await Task.WhenAny(saving, Task.Delay(SaveTimeout));
        _canClose = true;
        Close();
    }

    private static RouteRowViewModel? RowAt(object? source) =>
        (source as Visual)?.FindAncestorOfType<ListBoxItem>(includeSelf: true)?.DataContext as RouteRowViewModel;

    private void OnFilterKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape && Routes.Filter.Length > 0)
        {
            Routes.Filter = "";
            e.Handled = true;
        }
        else if (e.Key == Key.Down && Routes.Rows.Count > 0)
        {
            Routes.SelectedRow ??= Routes.Rows[0];
            FocusSelectedRow();
            e.Handled = true;
        }
    }

    private void OnListKeyDown(object? sender, KeyEventArgs e)
    {
        if (Routes.SelectedRow is not RouteRowViewModel row) return;

        // Holding a key down must not switch a route on and off over and over.
        bool isFirstPress = e.Key != _heldKey;
        _heldKey = e.Key;
        switch (e.KeyModifiers, e.Key)
        {
            case (KeyModifiers.None, Key.Space):
                if (isFirstPress && _viewModel.CanEdit) row.ToggleBlocked();
                break;
            case (KeyModifiers.None, Key.Enter):
                if (isFirstPress) Routes.ToggleExpanded(row);
                break;
            case (KeyModifiers.None, Key.Right):
                Routes.StepIn();
                break;
            case (KeyModifiers.None, Key.Left):
                Routes.StepOut();
                break;
            case (KeyModifiers.Control, Key.C):
                if (isFirstPress) _viewModel.CopyAddresses.Execute(row);
                break;
            default:
                return;
        }

        FocusSelectedRow();
        e.Handled = true;
    }

    /// <summary>Selects a row wherever it is clicked, including on its switch and latency.</summary>
    private void OnListPressed(object? sender, PointerPressedEventArgs e)
    {
        if (RowAt(e.Source) is RouteRowViewModel row) Routes.SelectedRow = row;
    }

    /// <summary>
    /// Opens or closes a location when its name is clicked. The ping and the switch next to it have
    /// uses of their own, so clicks there never do that, not even while the switch is disabled.
    /// </summary>
    private void OnListTapped(object? sender, TappedEventArgs e)
    {
        var columns = (e.Source as Visual)?.FindAncestorOfType<RouteColumns>(includeSelf: true);
        if (columns is null || e.GetPosition(columns).X >= columns.DescriptionWidth) return;

        if (RowAt(columns) is RouteRowViewModel row) Routes.ToggleExpanded(row);
    }

    /// <summary>The menu is about a row, so there is none for the empty space below the rows.</summary>
    private void OnListContextRequested(object? sender, ContextRequestedEventArgs e)
    {
        if (RowAt(e.Source) is RouteRowViewModel row) Routes.SelectedRow = row;
        else e.Handled = true;
    }

    private void FocusSelectedRow()
    {
        if (Routes.SelectedRow is not RouteRowViewModel row) return;

        RouteList.ScrollIntoView(row);
        RouteList.UpdateLayout();
        RouteList.ContainerFromItem(row)?.Focus(NavigationMethod.Directional);
    }

    private void OnGameMenuOpened(object? sender, EventArgs e)
    {
        _viewModel.GamePicker.IsOpen = true;
        GameChoices.UpdateLayout();
        GameChoices.GetVisualDescendants().OfType<Button>().FirstOrDefault()?.Focus();
    }

    private void OnGameMenuClosed(object? sender, EventArgs e) => _viewModel.GamePicker.IsOpen = false;

    /// <summary>Closes the menu once a game was picked.</summary>
    private void OnGamePickerChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(GamePickerViewModel.IsOpen) && !_viewModel.GamePicker.IsOpen)
        {
            GameButton.Flyout?.Hide();
        }
    }

    private async void OnAppIdKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Key != Key.Enter) return;

        e.Handled = true;
        await _viewModel.GamePicker.ChooseAppIdAsync();
    }
}
