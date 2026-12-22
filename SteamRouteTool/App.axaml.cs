using System;
using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using Avalonia.Threading;
using SteamRouteTool.Services;
using SteamRouteTool.Services.Firewall;
using SteamRouteTool.ViewModels;
using SteamRouteTool.Views;

namespace SteamRouteTool;

/// <summary>Puts the parts of the tool together and opens the window.</summary>
internal partial class App : Application
{
    public override void Initialize() => AvaloniaXamlLoader.Load(this);

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            var settingsFile = new SettingsFile();
            Settings settings = settingsFile.Load();
            var viewModel = new MainViewModel(
                new SdrConfigClient(),
                PlatformFirewall.Create(),
                new IcmpPinger(TimeSpan.FromMilliseconds(settings.PingTimeoutMs)),
                new WindowClipboard(() => desktop.MainWindow),
                settingsFile,
                settings);

            desktop.MainWindow = new MainWindow(viewModel);
            desktop.MainWindow.Opened += async (_, _) => await viewModel.StartAsync();
            Dispatcher.UIThread.UnhandledException += (_, e) =>
            {
                viewModel.ShowUnexpected(e.Exception);
                e.Handled = true;
            };
        }

        base.OnFrameworkInitializationCompleted();
    }
}
