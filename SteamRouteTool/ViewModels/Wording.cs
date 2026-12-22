namespace SteamRouteTool.ViewModels;

internal static class Wording
{
    /// <summary>"1 relay", "4 relays".</summary>
    public static string Count(int number, string noun) => $"{number} {noun}{(number == 1 ? "" : "s")}";
}
