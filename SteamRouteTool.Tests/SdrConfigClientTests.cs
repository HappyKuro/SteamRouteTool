using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using SteamRouteTool.Models;
using SteamRouteTool.Services;
using Xunit;

namespace SteamRouteTool.Tests;

public class SdrConfigClientTests
{
    [Fact]
    public async Task Locations_are_read_from_steams_answer()
    {
        const string Json = """
            {
              "revision": 1797464577,
              "pops": {
                "ams": {
                  "desc": "Amsterdam (Netherlands)", "geo": [4.9, 52.37], "partners": 1, "tier": 1,
                  "relays": [
                    { "ipv4": "155.133.248.36", "port_range": [27015, 27060] },
                    { "ipv4": "155.133.248.37", "port_range": [27015, 27140] }
                  ]
                },
                "eat": { "aliases": ["mwh"], "desc": "Wenatchee (Washington)", "partners": 3 },
                "2nd": { "relays": [{ "ipv4": "10.0.0.1" }] }
              },
              "certs": ["x"], "typical_pings": [["ams", "2nd", 12]], "success": true
            }
            """;

        IReadOnlyList<RelayLocation> locations = await Get(Json);

        // Locations without relays are left out.
        Assert.Equal(["ams", "2nd"], locations.Select(location => location.Code));
        Assert.Equal("Amsterdam (Netherlands)", locations[0].Name);
        Assert.Equal(
            [
                new Relay(IPAddress.Parse("155.133.248.36"), new PortRange(27015, 27060)),
                new Relay(IPAddress.Parse("155.133.248.37"), new PortRange(27015, 27140)),
            ],
            locations[0].Relays);

        // Without a name or ports there are fallbacks.
        Assert.Equal("2nd", locations[1].Name);
        Assert.Equal(PortRange.SteamDefault, locations[1].Relays[0].Ports);
    }

    [Fact]
    public async Task Unusable_relays_are_skipped()
    {
        const string Json = """
            {
              "pops": {
                "ams": { "relays": [
                  { "ipv4": "*" }, { "ipv4": "" }, { "ipv4": null }, {}, null, { "ipv4": "10.0.0.0/8" },
                  { "ipv4": "10.1" }, { "ipv4": "example.com" }, { "ipv4": "::1" }, { "ipv4": "10.0.0.256" },
                  { "ipv4": " 10.0.0.1 ", "port_range": [9, 3] }, { "ipv4": "10.0.0.1" }
                ] },
                "nul": null,
                "all": { "relays": [{ "ipv4": "*" }] },
                "ct1": { "desc": "Cloud-Test one", "relays": [{ "ipv4": "10.0.0.9" }] },
                "cloud-test2": { "relays": [{ "ipv4": "10.0.0.8" }] }
              }
            }
            """;

        RelayLocation location = Assert.Single(await Get(Json));

        Relay relay = Assert.Single(location.Relays);
        Assert.Equal(new Relay(IPAddress.Parse("10.0.0.1"), PortRange.SteamDefault), relay);
    }

    [Fact]
    public async Task An_unknown_app_id_is_explained()
    {
        var error = await Assert.ThrowsAsync<SdrConfigException>(() => Get(
            """{"success":false,"message":"Failed to get appinfo"}""",
            HttpStatusCode.InternalServerError));

        Assert.Contains("440", error.Message);
        Assert.Contains("Failed to get appinfo", error.Message);
    }

    [Theory]
    [InlineData("<html>Bad gateway</html>", HttpStatusCode.BadGateway, "502")]
    [InlineData("", HttpStatusCode.ServiceUnavailable, "503")]
    [InlineData("<html>Sign in to the Wi-Fi</html>", HttpStatusCode.OK, "could not be read")]
    [InlineData("""{"pops":{"ams":{"relays":[{"ipv4":"10.0""", HttpStatusCode.OK, "could not be read")]
    [InlineData("""{"pops":"none"}""", HttpStatusCode.OK, "")]
    [InlineData("", HttpStatusCode.OK, "could not be read")]
    [InlineData("null", HttpStatusCode.OK, "no relays")]
    [InlineData("{}", HttpStatusCode.OK, "no relays")]
    [InlineData("""{"pops":{}}""", HttpStatusCode.OK, "no relays")]
    public async Task Broken_answers_become_readable_errors(string body, HttpStatusCode status, string expected)
    {
        var error = await Assert.ThrowsAsync<SdrConfigException>(() => Get(body, status));

        Assert.Contains(expected, error.Message);
    }

    [Fact]
    public async Task Connection_problems_and_timeouts_become_readable_errors()
    {
        foreach (Exception problem in new Exception[] { new HttpRequestException(), new TaskCanceledException() })
        {
            var client = new SdrConfigClient(new StubHandler(_ => throw problem));

            var error = await Assert.ThrowsAsync<SdrConfigException>(
                () => client.GetLocationsAsync(440, CancellationToken.None));
            Assert.Contains("could not be reached", error.Message);
        }
    }

    [Fact]
    public async Task Cancelling_is_not_reported_as_an_error()
    {
        using var cancel = new CancellationTokenSource();
        var client = new SdrConfigClient(new StubHandler(_ =>
        {
            cancel.Cancel();
            throw new TaskCanceledException();
        }));

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => client.GetLocationsAsync(440, cancel.Token));
    }

    [Fact]
    public async Task The_right_game_is_requested()
    {
        HttpRequestMessage? sent = null;
        var client = new SdrConfigClient(new StubHandler(request =>
        {
            sent = request;
            return new HttpResponseMessage { Content = new StringContent("""{"pops":{"a":{"relays":[{"ipv4":"1.1.1.1"}]}}}""") };
        }));

        await client.GetLocationsAsync(1422450, CancellationToken.None);

        Assert.Equal("https://api.steampowered.com/ISteamApps/GetSDRConfig/v1?appid=1422450", sent!.RequestUri!.AbsoluteUri);
        Assert.StartsWith("SteamRouteTool/", sent.Headers.UserAgent.ToString());
    }

    private static Task<IReadOnlyList<RelayLocation>> Get(string body, HttpStatusCode status = HttpStatusCode.OK)
    {
        var client = new SdrConfigClient(new StubHandler(_ => new HttpResponseMessage(status)
        {
            Content = new StringContent(body, Encoding.UTF8, "application/json"),
        }));
        return client.GetLocationsAsync(440, CancellationToken.None);
    }

    private sealed class StubHandler(Func<HttpRequestMessage, HttpResponseMessage> respond) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            try
            {
                return Task.FromResult(respond(request));
            }
            catch (Exception ex)
            {
                return Task.FromException<HttpResponseMessage>(ex);
            }
        }
    }
}
