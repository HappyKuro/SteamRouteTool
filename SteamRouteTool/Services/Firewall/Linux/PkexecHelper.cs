using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;

namespace SteamRouteTool.Services.Firewall.Linux;

/// <summary>
/// Starts this same program again as root. pkexec is the standard way for desktop programs to do
/// that: the desktop shows its own password prompt, and the window never sees the password.
/// </summary>
internal sealed class PkexecHelper : IHelperProcess
{
    // Exit codes from the pkexec manual.
    private const int PromptDismissed = 126;
    private const int NotAuthorized = 127;

    private readonly Process _process;

    private PkexecHelper(Process process)
    {
        _process = process;
    }

    public TextWriter Requests => _process.StandardInput;

    public TextReader Replies => _process.StandardOutput;

    public static IHelperProcess Start()
    {
        var start = new ProcessStartInfo("pkexec")
        {
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
        };

        string program = Environment.ProcessPath!;
        start.ArgumentList.Add(program);
        if (Path.GetFileNameWithoutExtension(program) == "dotnet")
        {
            // Started as "dotnet SteamRouteTool.dll" during development.
            start.ArgumentList.Add(Path.GetFullPath(Environment.GetCommandLineArgs()[0]));
        }

        start.ArgumentList.Add(RootHelper.Argument);

        try
        {
            return new PkexecHelper(Process.Start(start)!);
        }
        catch (Win32Exception ex)
        {
            throw new FirewallException(
                "The \"pkexec\" command is missing, so the tool cannot ask for your password. "
                + "Install polkit, or start the tool with sudo.",
                ex)
            {
                IsAccessDenied = true,
            };
        }
    }

    public async Task<FirewallException> ExplainEndAsync()
    {
        await _process.WaitForExitAsync().ConfigureAwait(false);
        return _process.ExitCode switch
        {
            PromptDismissed => new FirewallException("Seeing and changing what is blocked needs your password.")
            {
                IsAccessDenied = true,
            },
            NotAuthorized => new FirewallException(
                "Seeing and changing what is blocked needs administrator rights, and Linux did not grant them. "
                + "If you were not asked for your password, start the tool from a terminal.")
            {
                IsAccessDenied = true,
            },
            _ => new FirewallException($"The firewall helper ended unexpectedly (exit code {_process.ExitCode})."),
        };
    }

    public void Dispose() => _process.Dispose();
}
