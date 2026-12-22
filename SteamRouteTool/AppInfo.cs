namespace SteamRouteTool;

internal static class AppInfo
{
    /// <summary>For example "2.0.0".</summary>
    public static string Version { get; } = typeof(AppInfo).Assembly.GetName().Version!.ToString(3);
}
