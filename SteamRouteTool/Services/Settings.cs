using System;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using SteamRouteTool.Models;

namespace SteamRouteTool.Services;

/// <summary>What the tool remembers between runs, and a few things that can be tuned by hand.</summary>
internal sealed record Settings
{
    /// <summary>The game opened at start. The tool updates this one itself.</summary>
    public int AppId { get; init; } = 440;

    /// <summary>How long a relay may take to answer a ping.</summary>
    public int PingTimeoutMs { get; init; } = 1000;

    /// <summary>How many relays are pinged at the same time.</summary>
    public int MaxConcurrentPings { get; init; } = 16;

    /// <summary>Up to this latency, the bar is green.</summary>
    public int GoodPingMs { get; init; } = 50;

    /// <summary>Up to this latency, the bar is orange. Anything slower is red.</summary>
    public int FairPingMs { get; init; } = 100;

    [JsonIgnore]
    public LatencyScale Latency => new(GoodPingMs, FairPingMs);

    /// <summary>Returns the same settings with anything out of range brought back into it.</summary>
    public Settings Checked()
    {
        int good = Math.Clamp(GoodPingMs, 1, 10_000);
        return this with
        {
            AppId = Math.Max(AppId, 1),
            PingTimeoutMs = Math.Clamp(PingTimeoutMs, 100, 10_000),
            MaxConcurrentPings = Math.Clamp(MaxConcurrentPings, 1, 64),
            GoodPingMs = good,
            FairPingMs = Math.Clamp(FairPingMs, good, 10_000),
        };
    }
}

internal interface ISettingsStore
{
    Settings Load();

    void Save(Settings settings);
}

/// <summary>
/// Keeps the settings in settings.json: in %APPDATA%\SteamRouteTool on Windows and
/// ~/.config/SteamRouteTool on Linux. Settings are a convenience, so problems with the file never
/// stop the tool.
/// </summary>
internal sealed class SettingsFile(string path) : ISettingsStore
{
    /// <summary>Set when the file has a mistake in it. It is then left alone, so the mistake can be fixed.</summary>
    private bool _isDamaged;

    public SettingsFile()
        : this(DefaultPath)
    {
    }

    // On a new Linux account the folder may not exist yet. Without DoNotVerify this would be empty then.
    internal static string DefaultPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData, Environment.SpecialFolderOption.DoNotVerify),
        "SteamRouteTool",
        "settings.json");

    public Settings Load()
    {
        try
        {
            if (!File.Exists(path)) return new Settings();

            Settings? settings = JsonSerializer.Deserialize(File.ReadAllText(path), SettingsJson.Default.Settings);
            return (settings ?? new Settings()).Checked();
        }
        catch (Exception ex) when (ex is JsonException or IOException or UnauthorizedAccessException)
        {
            Trace.WriteLine($"Using default settings, {path} could not be read: {ex.Message}");
            _isDamaged = true;
            return new Settings();
        }
    }

    public void Save(Settings settings)
    {
        if (_isDamaged) return;

        try
        {
            // Written aside first, so a crash or a full disk cannot leave half a file.
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path + ".new", JsonSerializer.Serialize(settings, SettingsJson.Default.Settings));
            File.Move(path + ".new", path, overwrite: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Trace.WriteLine($"Could not save {path}: {ex.Message}");
        }
    }
}

[JsonSourceGenerationOptions(
    AllowTrailingCommas = true,
    PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    ReadCommentHandling = JsonCommentHandling.Skip,
    WriteIndented = true)]
[JsonSerializable(typeof(Settings))]
internal sealed partial class SettingsJson : JsonSerializerContext;
