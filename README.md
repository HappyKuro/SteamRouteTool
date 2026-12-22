# SteamRouteTool

Blocks individual Steam Datagram Relay (SDR) routes so games that matchmake through Valve's
relay network stop connecting you to data centres you don't want. Runs on Windows and Linux.

Steam publishes, per app, the list of relay locations and their IP addresses. SteamRouteTool
reads that list, pings every relay, and adds firewall rules for the ones you block. Valve's
matchmaking then routes you elsewhere.

> Blocking routes changes which servers you can be matched to and can increase queue times.
> Everything the tool writes is reversible from inside the app with **Clear rules**.

## Requirements

* **Windows** 10 or 11, 64-bit, with the Windows Defender Firewall service running
* **Linux**, 64-bit, with a desktop (X11, or Wayland with XWayland), `nft` from the *nftables*
  package and `pkexec` from *polkit*
* **Administrator rights**, because changing firewall rules needs them

The .NET runtime is part of the download, so there is nothing else to install.

## Getting started

**Windows:** start `SteamRouteTool.exe` and accept the UAC prompt.

**Linux:** unpack the archive, keep its files together, and start the program as your normal user:

```
chmod +x SteamRouteTool
./SteamRouteTool
```

Your desktop then asks for your password once per session. Only a small helper that changes the
firewall runs as root. The window doesn't, and it never sees the password.

The tool opens with Team Fortress 2 the first time, and with your last game after that. Click the
game's name at the top to switch.

### Which app ID should I use?

The menu has the games this is most often used with:

| Game | App ID |
| --- | --- |
| Team Fortress 2 | 440 |
| Counter-Strike 2 | 730 |
| Dota 2 | 570 |
| Deadlock | 1422450 |
| Rust | 252490 |

**Any other Steam app works too.** Type its app ID into the box in the same menu, or paste the
link of its store page.

Steam serves a shared default relay list for most apps. A few (Counter-Strike 2 and Dota 2 among
them) publish a larger one of their own.

## Using it

Each location is one row with its best latency. Click it to see the individual relays.

* **Switch:** blocks a location, or a single relay when the location is open. A dash in the middle
  of the switch means that only some of its relays are blocked.
* **Ping:** click a value to measure it again. The bar is green, orange or red depending on the
  limits in the settings. `no reply` means the relay didn't answer, `—` means there is no
  measurement.
* **Headings:** click *Location* or *Ping* to sort, and again to reverse. Sorting by ping is the
  quick way to find your nearest data centres.
* **Block all:** blocks every location in the list. With a filter it becomes **Block shown** and only
  covers what the filter shows.
* **Filter:** matches names, Valve's short location codes and IP addresses, so typing `162.254`
  shows every location using that block.
* **Right-click** a row to block it, ping it or copy its IP addresses.
* **Clear rules:** removes every rule the tool ever created, for all games.

| Key | Action |
| --- | --- |
| `Space` | Block or unblock the selected row |
| `Enter` | Show or hide a location's relays |
| `←` `→` | Step into or out of a location |
| `Ctrl+C` | Copy IP addresses |
| `Ctrl+F` | Jump to the filter, `Esc` clears it |
| `F5` | Ping all |

## How blocking works

Outbound traffic to the relays you block is dropped: UDP and TCP on the ports Steam publishes for
them, and ICMP.

* Blocked relays stop answering pings, so they keep the latency from before the block, or show `—`.
  That is the ICMP rule working, not a fault.
* Rules apply to the whole computer, not only to the game.
* Blocks stay when you close the tool or restart the computer. At start the tool reads the firewall,
  so the switches always show what is really blocked.

### Windows

Every blocked location has three outbound rules in Windows Firewall. You can find them in `wf.msc`
under the group **SteamRouteTool**:

```
SteamRouteTool-UDP-<location>
SteamRouteTool-TCP-<location>
SteamRouteTool-ICMP-<location>
```

Rules from all earlier versions are recognised. Anything left behind by the older **TF2RoutingTool**
is removed at start.

### Linux

All rules are in an nftables table of their own, so ufw, firewalld and Docker are not affected:

```
sudo nft list table inet steamroutetool
```

Linux forgets firewall rules when it restarts, so while something is blocked the tool keeps a small
systemd service, `steamroutetool.service`, that loads `/etc/steamroutetool/rules.nft` at start. Both
are removed again once nothing is blocked. Without systemd, or where `/etc` is read-only, blocks work
until the next restart, and the tool says so.

## Settings

The tool remembers the last game in `settings.json`, in `%APPDATA%\SteamRouteTool` on Windows and
`~/.config/SteamRouteTool` on Linux. A few other things can be changed there by hand while the tool
is closed:

| Key | Default | Meaning |
| --- | --- | --- |
| `appId` | `440` | Game to open at start. The tool updates this itself |
| `pingTimeoutMs` | `1000` | How long to wait for a reply to a ping |
| `maxConcurrentPings` | `16` | How many relays are pinged at once |
| `goodPingMs` | `50` | At or below this, latency is green |
| `fairPingMs` | `100` | At or below this, orange. Above it, red |

If the file has a mistake in it, the tool uses the defaults and leaves the file alone until it is fixed.

## Building

You need the [.NET 11 SDK](https://dotnet.microsoft.com/download), on either system:

```
dotnet build
dotnet test
```

To make the downloads:

```
dotnet publish SteamRouteTool -c Release -r win-x64
dotnet publish SteamRouteTool -c Release -r linux-x64
```

They end up in `SteamRouteTool/bin/Release/net11.0/<system>/publish`. The one for Linux consists of
three files that belong together, so pack that folder into an archive.

Layout:

```
SteamRouteTool/
  Models/              Plain data: relays, locations, port ranges, games
  Services/            Steam's relay list, pings, settings
    Firewall/          What blocking means, independent of the system
      Windows/         Windows Firewall, through its COM API
      Linux/           nftables, the root helper and the start-up service
  ViewModels/          What the window shows and does, without any UI code
  Views/, Styles/      The window (Avalonia)
SteamRouteTool.Tests/  Runs everything above, including the window, with a fake network and firewall
```

## Troubleshooting

**"Changing firewall rules needs administrator rights."** Close the tool and start it again with
*Run as administrator*.

**"Steam could not be reached."** Check your connection and press **Try again**. **Clear rules** works
without a connection.

**"Steam has no relay list for app ID …"** That app ID isn't valid. Check the number in the game's
store link.

**Linux: "The nft command is missing."** Install the package `nftables`.

**Linux: no password prompt appears.** Your desktop has no polkit agent running. Start the tool from a
terminal, and it asks there.

**A game still connects to a blocked location.** Another firewall may have replaced Windows Firewall.
The tool shows a warning when Windows Firewall is turned off.

## Credits

#### Froody
Tool creation.
#### Avalonia
User interface framework, licensed under MIT. https://github.com/AvaloniaUI/Avalonia
#### Inter
Typeface, licensed under the SIL Open Font License. https://github.com/rsms/inter
#### Feather
Icons, licensed under MIT. https://github.com/feathericons/feather
