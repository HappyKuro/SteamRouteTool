using System;
using System.Runtime.InteropServices;
using Avalonia.Controls;
using Avalonia.Media;

namespace SteamRouteTool.Views;

internal static class TitleBar
{
    // Attribute for DwmSetWindowAttribute, since Windows 11. Older versions ignore it.
    private const int CaptionColor = 35;

    /// <summary>Gives the title bar the window's own colour, where the system allows that.</summary>
    public static void Match(Window window)
    {
        if (!OperatingSystem.IsWindows()) return;
        if (window.TryGetPlatformHandle() is not { } handle) return;
        if (window.Background is not ISolidColorBrush { Color: Color color }) return;

        int value = color.R | (color.G << 8) | (color.B << 16);
        _ = DwmSetWindowAttribute(handle.Handle, CaptionColor, ref value, sizeof(int));
    }

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);
}
