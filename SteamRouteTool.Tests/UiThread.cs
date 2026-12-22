using System;
using System.Threading;
using System.Threading.Tasks;
using Avalonia;
using Avalonia.Headless;
using Avalonia.Threading;
using Xunit;

[assembly: CollectionBehavior(DisableTestParallelization = true)]

namespace SteamRouteTool.Tests;

/// <summary>
/// Runs tests on the UI thread of the real app, without showing anything on screen. Code after an
/// await therefore resumes in the same order as in the real program.
/// </summary>
internal static class UiThread
{
    private static readonly HeadlessUnitTestSession Session =
        HeadlessUnitTestSession.StartNew(typeof(UiThread), AvaloniaTestIsolationLevel.PerAssembly);

    /// <summary>Found by name when the session starts.</summary>
    public static AppBuilder BuildAvaloniaApp() => AppBuilder.Configure<App>()
        .UseSkia()
        .UseHarfBuzz()
        .WithInterFont()
        .UseHeadless(new AvaloniaHeadlessPlatformOptions { UseHeadlessDrawing = false, OverlayPopups = true });

    public static void Run(Func<Task> test)
    {
        Exception? unhandled = null;
        Task<bool> running = Session.Dispatch(
            async () =>
            {
                DispatcherUnhandledExceptionEventHandler onUnhandled = (_, e) =>
                {
                    unhandled = e.Exception;
                    e.Handled = true;
                };

                Dispatcher.UIThread.UnhandledException += onUnhandled;
                try
                {
                    await test();
                }
                finally
                {
                    Dispatcher.UIThread.UnhandledException -= onUnhandled;
                }

                return true;
            },
            CancellationToken.None);

        if (Task.WaitAny([running], TimeSpan.FromSeconds(20)) < 0) throw new TimeoutException("The test hangs.");
        running.GetAwaiter().GetResult();
        if (unhandled is not null) throw new InvalidOperationException("An event handler failed.", unhandled);
    }

    /// <summary>Lets everything that is ready to run finish, including layout.</summary>
    public static async Task Settle()
    {
        for (int i = 0; i < 3; i++) await Dispatcher.Yield(DispatcherPriority.SystemIdle);
    }
}
