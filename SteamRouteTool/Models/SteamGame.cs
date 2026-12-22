using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace SteamRouteTool.Models;

/// <summary>A Steam app whose relays can be listed.</summary>
internal sealed partial record SteamGame(int AppId, string Name)
{
    /// <summary>
    /// Shortcuts for the game picker. Not a whitelist: Steam publishes a relay list for any
    /// valid app ID.
    /// </summary>
    public static IReadOnlyList<SteamGame> Known { get; } =
    [
        new(440, "Team Fortress 2"),
        new(730, "Counter-Strike 2"),
        new(570, "Dota 2"),
        new(1422450, "Deadlock"),
        new(252490, "Rust"),
    ];

    public static SteamGame FromAppId(int appId) =>
        Known.FirstOrDefault(game => game.AppId == appId)
        ?? new SteamGame(appId, $"App {appId}");

    /// <summary>Accepts an app ID ("440") or a store link that contains one.</summary>
    public static bool TryParseAppId(string? text, out int appId)
    {
        string candidate = (text ?? string.Empty).Trim();

        Match link = StoreLink().Match(candidate);
        if (link.Success) candidate = link.Groups[1].Value;

        return int.TryParse(candidate, NumberStyles.None, CultureInfo.InvariantCulture, out appId) && appId > 0;
    }

    [GeneratedRegex(@"store\.steampowered\.com/app/(\d+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex StoreLink();
}
