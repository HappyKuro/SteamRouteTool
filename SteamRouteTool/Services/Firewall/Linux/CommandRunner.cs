using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace SteamRouteTool.Services.Firewall.Linux;

internal sealed record CommandResult(int ExitCode, string Output, string Error);

/// <summary>Runs system tools. Only used as root.</summary>
internal interface ICommandRunner
{
    /// <summary>Returns the full path of a tool, or null when it is not installed.</summary>
    string? Find(string command);

    /// <param name="input">Text the command reads from its standard input.</param>
    CommandResult Run(string path, IReadOnlyList<string> arguments, string input = "");
}

internal sealed class CommandRunner : ICommandRunner
{
    /// <summary>
    /// Where system tools live. PATH is not used, because it could lead to a program that is not
    /// meant to run as root. The last folder is NixOS.
    /// </summary>
    private static readonly string[] Folders =
        ["/usr/sbin", "/usr/bin", "/sbin", "/bin", "/run/current-system/sw/bin"];

    public string? Find(string command) =>
        Folders.Select(folder => Path.Combine(folder, command)).FirstOrDefault(File.Exists);

    public CommandResult Run(string path, IReadOnlyList<string> arguments, string input = "")
    {
        var start = new ProcessStartInfo(path, arguments)
        {
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        start.Environment["LC_ALL"] = "C"; // Plain English output.

        using Process process = Process.Start(start)!;
        Task<string> output = process.StandardOutput.ReadToEndAsync();
        Task<string> error = process.StandardError.ReadToEndAsync();
        try
        {
            process.StandardInput.Write(input);
            process.StandardInput.Close();
        }
        catch (IOException)
        {
            // The command ended without reading everything. Its exit code tells why.
        }

        process.WaitForExit();
        return new CommandResult(process.ExitCode, output.GetAwaiter().GetResult(), error.GetAwaiter().GetResult());
    }
}
