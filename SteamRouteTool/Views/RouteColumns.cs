using System.Linq;
using Avalonia.Controls;

namespace SteamRouteTool.Views;

/// <summary>
/// The columns of the route list: arrow, name, location code, ping and block switch. The headings
/// and every row use this, so they always line up.
/// </summary>
internal sealed class RouteColumns : Grid
{
    private const int DescriptionColumns = 3;

    public RouteColumns()
    {
        ColumnDefinitions = new ColumnDefinitions("34,*,54,176,132");
    }

    /// <summary>Where the part that describes the row ends, and the ping and the switch begin.</summary>
    public double DescriptionWidth => ColumnDefinitions.Take(DescriptionColumns).Sum(column => column.ActualWidth);
}
