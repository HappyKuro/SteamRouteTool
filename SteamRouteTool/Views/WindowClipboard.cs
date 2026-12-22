using System;
using System.Diagnostics;
using System.Threading.Tasks;
using Avalonia.Controls;
using Avalonia.Input.Platform;

namespace SteamRouteTool.Views;

/// <summary>The system clipboard, which belongs to a window here.</summary>
internal sealed class WindowClipboard(Func<TopLevel?> getWindow) : Services.IClipboard
{
    public async Task<bool> TrySetTextAsync(string text)
    {
        if (getWindow()?.Clipboard is not { } clipboard) return false;

        try
        {
            await clipboard.SetTextAsync(text);
            return true;
        }
        catch (Exception ex)
        {
            // Every system fails in its own way here, for example when another program holds on to it.
            Trace.WriteLine("The clipboard is not available: " + ex.Message);
            return false;
        }
    }
}
