using System;
using Avalonia;
using SteamRouteTool.Services.Firewall.Linux;

namespace SteamRouteTool;

internal static class Program
{
    [STAThread]
    public static int Main(string[] args)
    {
        // On Linux the window starts the program a second time, as root, to change the firewall.
        if (args is [RootHelper.Argument])
        {
            RootHelper.RunAsync(Console.In, Console.Out, NftablesFirewall.Create()).GetAwaiter().GetResult();
            return 0;
        }

        return AppBuilder.Configure<App>()
            .UsePlatformDetect()
            .WithInterFont()
            .LogToTrace()
            .StartWithClassicDesktopLifetime(args);
    }
}
