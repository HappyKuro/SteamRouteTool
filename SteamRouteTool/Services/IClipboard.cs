using System.Threading.Tasks;

namespace SteamRouteTool.Services;

internal interface IClipboard
{
    /// <summary>Returns false when the clipboard cannot be used right now.</summary>
    Task<bool> TrySetTextAsync(string text);
}
