using System;
using System.Diagnostics;
using System.IO;

namespace SteamRouteTool.Services.Firewall.Linux;

/// <summary>
/// Linux forgets firewall rules when it restarts. This adds a small systemd service that loads the
/// blocks again, so they last until they are removed, like they do on Windows.
/// </summary>
/// <param name="root">The root folder. Only tests use another one.</param>
internal sealed class BootRules(ICommandRunner commands, string root = "/")
{
    private const string ServiceName = "steamroutetool.service";

    private string SystemdFolder => Path.Combine(root, "run/systemd/system");

    private string RulesFolder => Path.Combine(root, "etc/steamroutetool");

    private string RulesPath => Path.Combine(RulesFolder, "rules.nft");

    private string ServicePath => Path.Combine(root, "etc/systemd/system", ServiceName);

    /// <summary>Whether systemd runs this computer. The folder is how systemd says so itself.</summary>
    public bool IsSupported => Directory.Exists(SystemdFolder);

    /// <summary>Whether the current blocks are loaded again at the next start.</summary>
    public bool AreSaved => IsSupported && File.Exists(RulesPath) && File.Exists(ServicePath);

    /// <summary>
    /// Has <paramref name="script"/> loaded at every start. Not all systems allow that, and the
    /// blocks work without it until the next restart, so failing here is not an error.
    /// </summary>
    public void Save(string script, string nftPath)
    {
        if (!IsSupported) return;

        try
        {
            // Written aside first, so a full disk or a crash cannot leave half a file.
            Directory.CreateDirectory(RulesFolder);
            File.WriteAllText(RulesPath + ".new", script);
            File.Move(RulesPath + ".new", RulesPath, overwrite: true);

            string service = Describe(nftPath);
            if (File.Exists(ServicePath) && File.ReadAllText(ServicePath) == service) return;

            File.WriteAllText(ServicePath, service);
            Systemctl("daemon-reload");
            Systemctl("enable", ServiceName);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Trace.WriteLine("The blocks will not survive a restart: " + ex.Message);
            Remove();
        }
    }

    /// <summary>Removes the service and everything else this class created.</summary>
    public void Remove()
    {
        try
        {
            if (Directory.Exists(RulesFolder)) Directory.Delete(RulesFolder, recursive: true);
            if (!File.Exists(ServicePath)) return;

            TrySystemctl("disable", ServiceName);
            File.Delete(ServicePath);
            TrySystemctl("daemon-reload");
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Trace.WriteLine("Could not remove the start-up service: " + ex.Message);
        }
    }

    private string Describe(string nftPath) =>
        $"""
        [Unit]
        Description=Block the Steam relays chosen in SteamRouteTool
        # nftables.service begins by removing all rules, so this has to come after it.
        After=nftables.service

        [Service]
        Type=oneshot
        RemainAfterExit=yes
        ExecStart={nftPath} -f {RulesPath}

        [Install]
        WantedBy=multi-user.target

        """.ReplaceLineEndings("\n");

    private void Systemctl(params string[] arguments)
    {
        string path = commands.Find("systemctl") ?? throw new IOException("systemctl was not found.");
        CommandResult result = commands.Run(path, arguments);
        if (result.ExitCode != 0) throw new IOException($"systemctl {string.Join(' ', arguments)}: {result.Error.Trim()}");
    }

    private void TrySystemctl(params string[] arguments)
    {
        try
        {
            Systemctl(arguments);
        }
        catch (IOException ex)
        {
            Trace.WriteLine(ex.Message);
        }
    }
}
