using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Headless;
using Avalonia.Input;
using Avalonia.Logging;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.VisualTree;
using SteamRouteTool.Models;
using SteamRouteTool.ViewModels;
using SteamRouteTool.Views;
using Xunit;

namespace SteamRouteTool.Tests;

/// <summary>Uses the real window with simulated mouse and keyboard input.</summary>
public class MainWindowTests
{
    [Fact]
    public void Everything_in_the_window_is_connected() => UiThread.Run(async () =>
    {
        ILogSink? before = Logger.Sink;
        var problems = new ProblemLog();
        Logger.Sink = problems;
        try
        {
            Screen screen = await Screen.OpenAsync();
            screen.App["ams"].IsBlocked = true;
            screen.Press(Key.F5);
            await UiThread.Settle();
            screen.Window.Close();
        }
        finally
        {
            Logger.Sink = before;
        }

        Assert.Empty(problems.Messages);
    });

    [Theory]
    [InlineData("Dark")]
    [InlineData("Light")]
    public void Every_colour_exists_in_every_theme(string theme)
    {
        UiThread.Run(() =>
        {
            ThemeVariant variant = theme == "Dark" ? ThemeVariant.Dark : ThemeVariant.Light;
            string[] names =
            [
                "Window", "Card", "Flyout", "Border", "Selected", "BlockedRow", "Text", "TextMuted", "TextBlocked",
                "Accent", "AccentText", "Focus", "Outline", "Blocked", "Track", "Good", "Fair", "Poor",
                "ErrorBack", "ErrorText", "WarningBack", "WarningText",
            ];

            Assert.All(names, name =>
            {
                Assert.True(Application.Current!.TryGetResource("Brush." + name, variant, out object? brush), name);
                Assert.IsAssignableFrom<ISolidColorBrush>(brush);
            });
            return Task.CompletedTask;
        });
    }

    [Fact]
    public void Text_uses_the_bundled_font() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();

        TextBlock title = screen.Find<TextBlock>().First(text => text.Text == "Team Fortress 2");

        Assert.Equal("Inter", title.FontFamily.FamilyNames.PrimaryFamilyName);
        Assert.True(FontManager.Current.TryGetGlyphTypeface(new Typeface(title.FontFamily, weight: FontWeight.Medium), out GlyphTypeface? medium));
        Assert.StartsWith("Inter", medium!.FamilyName);
        Assert.Equal(FontWeight.Medium, medium.Weight);
        screen.Window.Close();
    });

    [Fact]
    public void Clicking_a_location_shows_its_relays() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();

        await screen.ClickAsync(screen.Row("ams"), at: 0.2);
        Assert.True(screen.App["ams"].IsExpanded);
        Assert.Equal(5, screen.List.ItemCount);
        Assert.Same(screen.App["ams"], screen.App.Main.Routes.SelectedRow);
        Assert.Empty(screen.App.Firewall.Writes);

        await screen.ClickAsync(screen.Row("ams"), at: 0.3);
        Assert.False(screen.App["ams"].IsExpanded);
        screen.Window.Close();
    });

    [Fact]
    public void A_double_click_opens_a_location_like_a_single_one() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();

        await screen.ClickAsync(screen.Row("ams"), at: 0.2);
        await screen.ClickAsync(screen.Row("ams"), at: 0.2);

        Assert.True(screen.App["ams"].IsExpanded);
        screen.Window.Close();
    });

    [Fact]
    public void Clicking_the_switch_blocks_without_expanding() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();

        await screen.ClickAsync(screen.Switch("tyo"));
        Assert.True(screen.App["tyo"].IsBlocked);
        Assert.True(screen.Switch("tyo").IsChecked);
        Assert.False(screen.App["tyo"].IsExpanded);
        Assert.Same(screen.App["tyo"], screen.App.Main.Routes.SelectedRow);

        // With one relay open again the switch is in the middle, and a click then opens the rest.
        screen.App["tyo"].Relays[0].IsBlocked = false;
        await UiThread.Settle();
        Assert.Null(screen.Switch("tyo").IsChecked);
        await screen.ClickAsync(screen.Switch("tyo"));
        Assert.False(screen.Switch("tyo").IsChecked);
        Assert.Equal(["tyo:3", "tyo:2", "tyo:0"], screen.App.Firewall.Writes);
        screen.Window.Close();
    });

    [Fact]
    public void A_refused_change_flips_the_switch_back() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        screen.App.Firewall.WriteError = new("No.");

        await screen.ClickAsync(screen.Switch("ams"));

        Assert.False(screen.Switch("ams").IsChecked);
        Assert.Contains(screen.Find<TextBlock>(), text => text.IsEffectivelyVisible && text.Text == "Your change was not saved");
        screen.Window.Close();
    });

    [Fact]
    public void Switches_wait_until_the_firewall_was_read() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync(app => app.Firewall.ReadGate = new TaskCompletionSource());
        Assert.False(screen.Switch("ams").IsEffectivelyEnabled);
        await screen.ClickAsync(screen.Switch("ams"));
        screen.List.ContainerFromItem(screen.App["ams"])!.Focus();
        screen.Press(Key.Space);
        await UiThread.Settle();
        Assert.Empty(screen.App.Firewall.Writes);
        Assert.False(screen.App["ams"].IsExpanded);

        // Looking around works meanwhile.
        await screen.ClickAsync(screen.Row("ams"), at: 0.2);
        Assert.True(screen.App["ams"].IsExpanded);

        screen.App.Firewall.ReadGate!.SetResult();
        await UiThread.Settle();
        Assert.True(screen.Switch("ams").IsEffectivelyEnabled);
        screen.Window.Close();
    });

    [Fact]
    public void Clicking_the_latency_pings_only_that_row() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        screen.App.Pinger.Pinged.Clear();

        Button latency = screen.Row("ams").GetVisualDescendants().OfType<Button>().First(button => button is not ToggleButton);
        await screen.ClickAsync(latency);

        Assert.Equal(["10.0.1.1", "10.0.1.2"], screen.App.Pinger.Pinged);
        Assert.False(screen.App["ams"].IsExpanded);
        screen.Window.Close();
    });

    [Fact]
    public void The_list_works_with_the_keyboard_alone() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        RouteListViewModel routes = screen.App.Main.Routes;

        screen.Press(Key.F, RawInputModifiers.Control);
        Assert.True(screen.Filter.IsKeyboardFocusWithin);
        screen.Window.KeyTextInput("10.0");
        await UiThread.Settle();
        Assert.Equal("10.0", routes.Filter);
        screen.Press(Key.Escape);
        Assert.Equal("", routes.Filter);

        screen.Press(Key.Down); // From the filter into the list.
        await UiThread.Settle();
        Assert.Same(screen.App["ams"], routes.SelectedRow);
        Assert.Same(screen.App["ams"], screen.FocusedRow);

        screen.Press(Key.Right); // Opens.
        screen.Press(Key.Right); // Enters.
        Assert.Same(screen.App["ams"].Relays[0], screen.FocusedRow);
        screen.Press(Key.Down);
        Assert.Same(screen.App["ams"].Relays[1], screen.FocusedRow);

        screen.Press(Key.Space);
        await UiThread.Settle();
        Assert.Equal(["ams:1"], screen.App.Firewall.Writes);
        Assert.Same(screen.App["ams"].Relays[1], screen.FocusedRow);

        screen.Press(Key.C, RawInputModifiers.Control);
        Assert.Equal("10.0.1.2", screen.App.Clipboard.Text);

        screen.Press(Key.Left); // Back to the location.
        screen.Press(Key.Enter); // Closes.
        Assert.False(screen.App["ams"].IsExpanded);
        Assert.Same(screen.App["ams"], screen.FocusedRow);
        screen.Window.Close();
    });

    [Fact]
    public void Holding_space_switches_only_once() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        screen.List.ContainerFromItem(screen.App["ams"])!.Focus();
        screen.App.Main.Routes.SelectedRow = screen.App["ams"];

        for (int i = 0; i < 4; i++) screen.Window.KeyPress(Key.Space, RawInputModifiers.None, PhysicalKey.Space, " ");
        screen.Window.KeyRelease(Key.Space, RawInputModifiers.None, PhysicalKey.Space, " ");
        await UiThread.Settle();
        Assert.Equal(["ams:2"], screen.App.Firewall.Writes);

        screen.Press(Key.Space);
        await UiThread.Settle();
        Assert.Equal(["ams:2", "ams:0"], screen.App.Firewall.Writes);
        screen.Window.Close();
    });

    [Fact]
    public void A_key_released_in_another_window_does_not_count_as_held() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        screen.List.ContainerFromItem(screen.App["ams"])!.Focus();
        screen.App.Main.Routes.SelectedRow = screen.App["ams"];
        screen.Window.KeyPress(Key.Space, RawInputModifiers.None, PhysicalKey.Space, " ");

        // The password prompt on Linux takes over right away and gets the release instead.
        screen.Deactivate();

        screen.Press(Key.Space);
        await UiThread.Settle();
        Assert.Equal(["ams:2", "ams:0"], screen.App.Firewall.Writes);
        screen.Window.Close();
    });

    [Fact]
    public void Scrolling_never_changes_what_is_blocked() => UiThread.Run(async () =>
    {
        List<RelayLocation> many = Enumerable.Range(10, 80)
            .Select(i => Sample.Location($"l{i}", $"Location {i}", $"10.1.{i}.1", $"10.1.{i}.2"))
            .ToList();
        Screen screen = await Screen.OpenAsync(app =>
        {
            app.Directory.Games[440] = () => Task.FromResult<IReadOnlyList<RelayLocation>>(many);
            for (int i = 10; i < 90; i += 3) app.Firewall.Blocked[$"l{i}"] = Sample.Addresses($"10.1.{i}.1", $"10.1.{i}.2");
            for (int i = 11; i < 90; i += 3) app.Firewall.Blocked[$"l{i}"] = Sample.Addresses($"10.1.{i}.2");
        });
        Point middle = screen.List.TranslatePoint(new Point(300, 200), screen.Window)!.Value;

        var seen = new HashSet<string>();
        foreach (double direction in Enumerable.Repeat(-3.0, 25).Concat(Enumerable.Repeat(4.0, 25)))
        {
            screen.Window.MouseWheel(middle, new Vector(0, direction));
            await UiThread.Settle();
            foreach (ListBoxItem row in screen.List.GetVisualDescendants().OfType<ListBoxItem>().Where(row => row.IsVisible))
            {
                var location = (LocationViewModel)row.DataContext!;
                Assert.Equal(location.IsBlocked, row.GetVisualDescendants().OfType<ToggleButton>().Single().IsChecked);
                seen.Add(location.Code);
            }
        }

        Assert.Equal(80, seen.Count);
        Assert.Empty(screen.App.Firewall.Writes);
        screen.Window.Close();
    });

    [Fact]
    public void The_focus_stays_on_its_row_when_the_order_changes() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        screen.App.Main.Routes.SortBy(RouteSort.Ping);
        await screen.ClickAsync(screen.Row("ams"), at: 0.2);
        await screen.ClickAsync(screen.Row("ams"), at: 0.2);
        Assert.Same(screen.App["ams"], screen.FocusedRow);

        foreach (string address in new[] { "10.0.1.1", "10.0.1.2" }) screen.App.Pinger.Latencies[address] = 90;
        screen.Press(Key.F5);
        await UiThread.Settle();

        Assert.Equal("ams", screen.App.Main.Routes.Shown[^1].Code);
        Assert.Same(screen.App["ams"], screen.App.Main.Routes.SelectedRow);
        Assert.Same(screen.App["ams"], screen.FocusedRow);
        screen.Window.Close();
    });

    [Fact]
    public void The_right_click_menu_is_about_the_clicked_row() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();

        await screen.ClickAsync(screen.Row("waw"), at: 0.2, MouseButton.Right);
        List<MenuItem> items = screen.List.ContextMenu!.Items.OfType<MenuItem>().ToList();
        Assert.True(screen.List.ContextMenu.IsOpen);
        Assert.Equal(["Block", "Ping this location", "Copy IP address"], items.Select(item => item.Header));

        await screen.ClickAsync(items[0]);
        Assert.Equal(["waw:1"], screen.App.Firewall.Writes);

        // There is no menu for the empty space below the rows.
        Point below = screen.List.TranslatePoint(new Point(200, screen.List.Bounds.Height - 10), screen.Window)!.Value;
        screen.Window.MouseDown(below, MouseButton.Right);
        screen.Window.MouseUp(below, MouseButton.Right);
        await UiThread.Settle();
        Assert.False(screen.List.ContextMenu.IsOpen);
        screen.Window.Close();
    });

    [Fact]
    public void Games_are_switched_from_the_menu() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync(app =>
        {
            foreach (int appId in new[] { 730, 12345 }) app.Directory.Games[appId] = () => Task.FromResult(Sample.Locations);
        });
        var button = screen.Window.FindControl<Button>("GameButton")!;

        await screen.ClickAsync(button);
        Assert.True(button.Flyout!.IsOpen);
        screen.Press(Key.Down); // The first entry has the focus, and the arrow keys move it.
        Assert.Equal(730, ((screen.Window.FocusManager!.GetFocusedElement() as Button)?.DataContext as GameChoice)?.Game.AppId);
        Button entry = screen.Find<Button>().First(b => b.DataContext is GameChoice { Game.AppId: 730 });
        await screen.ClickAsync(entry);
        Assert.False(button.Flyout.IsOpen);
        Assert.Equal(730, screen.App.Main.Game.AppId);

        await screen.ClickAsync(button);
        TextBox box = screen.Find<TextBox>().First(b => b.Name == "AppIdBox");
        await screen.ClickAsync(box);
        screen.Window.KeyTextInput("abc");
        screen.Press(Key.Enter);
        await UiThread.Settle();
        Assert.True(button.Flyout.IsOpen); // With an explanation.
        Assert.NotNull(screen.App.Main.GamePicker.Error);

        box.Text = "12345";
        screen.Press(Key.Enter);
        await UiThread.Settle();
        Assert.False(button.Flyout.IsOpen);
        Assert.Equal("App 12345", screen.App.Main.Game.Name);

        await screen.ClickAsync(button);
        screen.Press(Key.Escape);
        await UiThread.Settle();
        Assert.False(button.Flyout.IsOpen);
        Assert.True(button.IsKeyboardFocusWithin);
        screen.Window.Close();
    });

    [Fact]
    public void Closing_waits_for_the_last_change() => UiThread.Run(async () =>
    {
        Screen screen = await Screen.OpenAsync();
        bool isClosed = false;
        screen.Window.Closed += (_, _) => isClosed = true;
        screen.App.Firewall.WriteGate = new TaskCompletionSource();
        await screen.ClickAsync(screen.Switch("ams"));

        screen.Window.Close();
        screen.Window.Close(); // Impatient.
        await UiThread.Settle();
        Assert.False(isClosed);

        screen.App.Firewall.WriteGate.SetResult();
        await UiThread.Settle();
        Assert.True(isClosed);
        Assert.Equal(2, screen.App.Firewall.Blocked["ams"].Count);
    });

    /// <summary>An open window and ways to use it like a person would.</summary>
    private sealed class Screen
    {
        private Screen(TestApp app)
        {
            App = app;
            Window = new MainWindow(app.Main);
        }

        public TestApp App { get; }

        public MainWindow Window { get; }

        public ListBox List => Window.FindControl<ListBox>("RouteList")!;

        public TextBox Filter => Window.FindControl<TextBox>("FilterBox")!;

        /// <summary>The row that has the keyboard focus, or null.</summary>
        public object? FocusedRow => (Window.FocusManager!.GetFocusedElement() as ListBoxItem)?.DataContext;

        public static async Task<Screen> OpenAsync(Action<TestApp>? prepare = null)
        {
            var app = new TestApp();
            prepare?.Invoke(app);
            var screen = new Screen(app);
            screen.Window.Show();
            _ = app.Main.StartAsync();
            await UiThread.Settle();
            return screen;
        }

        public IEnumerable<T> Find<T>() where T : Visual => Window.GetVisualDescendants().OfType<T>();

        public Control Row(string code) => List.ContainerFromItem(App[code])!;

        public ToggleButton Switch(string code) => Row(code).GetVisualDescendants().OfType<ToggleButton>().Single();

        /// <param name="at">How far across the control to click, from 0 to 1.</param>
        public async Task ClickAsync(Control control, double at = 0.5, MouseButton button = MouseButton.Left)
        {
            Point point = control.TranslatePoint(new Point(control.Bounds.Width * at, control.Bounds.Height / 2), Window)!.Value;
            Window.MouseMove(point);
            Window.MouseDown(point, button);
            Window.MouseUp(point, button);
            await UiThread.Settle();
        }

        /// <summary>Another window comes to the front. The headless platform has no other way to say so.</summary>
        public void Deactivate()
        {
            FieldInfo deactivated = typeof(WindowBase).GetField(
                nameof(WindowBase.Deactivated),
                BindingFlags.Instance | BindingFlags.NonPublic)!;
            ((EventHandler)deactivated.GetValue(Window)!).Invoke(Window, EventArgs.Empty);
        }

        public void Press(Key key, RawInputModifiers modifiers = RawInputModifiers.None)
        {
            Window.KeyPress(key, modifiers, PhysicalKey.None, null);
            Window.KeyRelease(key, modifiers, PhysicalKey.None, null);
        }
    }

    private sealed class ProblemLog : ILogSink
    {
        public List<string> Messages { get; } = [];

        public bool IsEnabled(LogEventLevel level, string area) => level >= LogEventLevel.Warning;

        public void Log(LogEventLevel level, string area, object? source, string messageTemplate) =>
            Messages.Add($"[{area}] {messageTemplate}");

        public void Log(LogEventLevel level, string area, object? source, string messageTemplate, params object?[] propertyValues) =>
            Messages.Add($"[{area}] {messageTemplate}: {string.Join(" | ", propertyValues)}");
    }
}
