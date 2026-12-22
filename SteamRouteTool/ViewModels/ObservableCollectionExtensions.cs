using System.Collections.Generic;
using System.Collections.ObjectModel;

namespace SteamRouteTool.ViewModels;

internal static class ObservableCollectionExtensions
{
    /// <summary>
    /// Makes a collection equal to <paramref name="wanted"/> by moving, adding and removing only
    /// what differs. Unlike refilling it, that keeps the list's selection and scroll position.
    /// </summary>
    public static void ChangeTo<T>(this ObservableCollection<T> items, IReadOnlyList<T> wanted)
        where T : class
    {
        var keep = new HashSet<T>(wanted);
        for (int i = items.Count - 1; i >= 0; i--)
        {
            if (!keep.Contains(items[i])) items.RemoveAt(i);
        }

        for (int i = 0; i < wanted.Count; i++)
        {
            if (i < items.Count && ReferenceEquals(items[i], wanted[i])) continue;

            int current = items.IndexOf(wanted[i]);
            if (current < 0) items.Insert(i, wanted[i]);
            else items.Move(current, i);
        }
    }
}
