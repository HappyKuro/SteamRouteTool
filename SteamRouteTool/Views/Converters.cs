using Avalonia.Data.Converters;

namespace SteamRouteTool.Views;

internal static class Converters
{
    /// <summary>For opacity: hides something but keeps its place, unlike IsVisible.</summary>
    public static readonly IValueConverter OneIfTrue = new FuncValueConverter<bool, double>(isTrue => isTrue ? 1 : 0);
}
