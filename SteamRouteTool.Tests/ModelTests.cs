using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using SteamRouteTool.Models;
using SteamRouteTool.Services;
using Xunit;

namespace SteamRouteTool.Tests;

public class ModelTests
{
    [Theory]
    [InlineData("27015-27060", "27015-27060")]
    [InlineData("27015-27060 27015-27140", "27015-27140")] // overlapping
    [InlineData("27061-27070 27015-27060", "27015-27070")] // adjacent, out of order
    [InlineData("100-200 120-130", "100-200")] // one inside the other
    [InlineData("80-80 443-443 27015-27020", "80,443,27015-27020")] // apart
    [InlineData("65535-65535 0-0", "0,65535")]
    public void Port_ranges_are_merged_for_the_firewall(string ranges, string expected)
    {
        IEnumerable<PortRange> parsed = ranges.Split(' ')
            .Select(range => range.Split('-').Select(int.Parse).ToArray())
            .Select(ends => new PortRange(ends[0], ends[1]));

        Assert.Equal(expected, PortRange.Format(parsed));
    }

    [Theory]
    [InlineData(-1, 10)]
    [InlineData(10, 9)]
    [InlineData(10, 65536)]
    public void Impossible_port_ranges_are_rejected(int low, int high)
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new PortRange(low, high));
    }

    [Theory]
    [InlineData("440", 440)]
    [InlineData("  730 ", 730)]
    [InlineData("https://store.steampowered.com/app/252490/Rust/", 252490)]
    [InlineData("store.steampowered.com/app/570", 570)]
    public void App_ids_are_read_from_numbers_and_store_links(string text, int expected)
    {
        Assert.True(SteamGame.TryParseAppId(text, out int appId));
        Assert.Equal(expected, appId);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("0")]
    [InlineData("-5")]
    [InlineData("4 40")]
    [InlineData("99999999999")]
    [InlineData("Rust")]
    [InlineData("https://example.com/app/440")]
    public void Anything_else_is_not_an_app_id(string? text)
    {
        Assert.False(SteamGame.TryParseAppId(text, out _));
    }

    [Fact]
    public void Unknown_games_are_named_after_their_app_id()
    {
        Assert.Equal("Rust", SteamGame.FromAppId(252490).Name);
        Assert.Equal("App 12345", SteamGame.FromAppId(12345).Name);
    }

    [Fact]
    public void Latency_is_graded_by_the_configured_limits()
    {
        var scale = new LatencyScale(GoodMs: 50, FairMs: 100);

        Assert.Equal(LatencyGrade.Unknown, scale.Grade(null));
        Assert.Equal(LatencyGrade.Good, scale.Grade(0));
        Assert.Equal(LatencyGrade.Good, scale.Grade(50));
        Assert.Equal(LatencyGrade.Fair, scale.Grade(51));
        Assert.Equal(LatencyGrade.Fair, scale.Grade(100));
        Assert.Equal(LatencyGrade.Poor, scale.Grade(101));

        Assert.Equal(0, scale.BarLength(null));
        Assert.Equal(0.5, scale.BarLength(100));
        Assert.Equal(1, scale.BarLength(900));
        Assert.True(scale.BarLength(0) > 0);
    }

    [Fact]
    public void Settings_stay_within_limits()
    {
        Settings settings = new Settings
        {
            AppId = -1,
            PingTimeoutMs = 1,
            MaxConcurrentPings = 5000,
            GoodPingMs = 80,
            FairPingMs = 20, // below good
        }.Checked();

        Assert.Equal((1, 100, 64), (settings.AppId, settings.PingTimeoutMs, settings.MaxConcurrentPings));
        Assert.Equal(new LatencyScale(80, 80), settings.Latency);
        Assert.Equal(new Settings(), new Settings().Checked());
    }

    [Fact]
    public void Settings_are_remembered_and_can_be_edited_by_hand()
    {
        using var folder = new TemporaryFolder();
        string path = folder.PathTo("sub/settings.json");
        Assert.Equal(new Settings(), new SettingsFile(path).Load());
        Assert.True(Path.IsPathRooted(SettingsFile.DefaultPath));

        new SettingsFile(path).Save(new Settings { AppId = 730 });
        Assert.Equal(730, new SettingsFile(path).Load().AppId);

        // Comments, a trailing comma and missing entries are fine.
        File.WriteAllText(path, """{ "appId": 570, /* mine */ "goodPingMs": 30, }""");
        Assert.Equal(new Settings { AppId = 570, GoodPingMs = 30 }, new SettingsFile(path).Load());
    }

    [Theory]
    [InlineData("damaged")]
    [InlineData("""{ "appId": "TF2" }""")]
    public void A_settings_file_with_a_mistake_is_not_overwritten(string text)
    {
        using var folder = new TemporaryFolder();
        string path = folder.PathTo("settings.json");
        File.WriteAllText(path, text);

        var file = new SettingsFile(path);
        Assert.Equal(new Settings(), file.Load());
        file.Save(new Settings { AppId = 730 });

        Assert.Equal(text, File.ReadAllText(path));
    }
}
