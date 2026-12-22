using System;
using System.Threading.Tasks;
using System.Windows.Input;

namespace SteamRouteTool.ViewModels;

/// <summary>Lets buttons, menus and shortcuts run a view model method.</summary>
internal sealed class Command : ICommand
{
    private readonly Func<object?, Task> _execute;
    private readonly Func<bool> _canExecute;

    public Command(Func<Task> execute, Func<bool>? canExecute = null)
        : this(_ => execute(), canExecute)
    {
    }

    public Command(Action execute, Func<bool>? canExecute = null)
        : this(_ => Run(execute), canExecute)
    {
    }

    private Command(Func<object?, Task> execute, Func<bool>? canExecute)
    {
        _execute = execute;
        _canExecute = canExecute ?? (() => true);
    }

    public event EventHandler? CanExecuteChanged;

    /// <summary>Creates a command that acts on its parameter, such as the clicked row.</summary>
    public static Command On<T>(Func<T, Task> execute, Func<bool>? canExecute = null) =>
        new(parameter => parameter is T target ? execute(target) : Task.CompletedTask, canExecute);

    /// <inheritdoc cref="On{T}(Func{T, Task}, Func{bool})"/>
    public static Command On<T>(Action<T> execute, Func<bool>? canExecute = null) =>
        On<T>(target => Run(() => execute(target)), canExecute);

    public bool CanExecute(object? parameter) => _canExecute();

    // Nothing can await a command, so unexpected errors go to the application's error handler.
    public async void Execute(object? parameter) => await _execute(parameter);

    /// <summary>Asks the view to check again whether the command is available.</summary>
    public void Refresh() => CanExecuteChanged?.Invoke(this, EventArgs.Empty);

    private static Task Run(Action action)
    {
        action();
        return Task.CompletedTask;
    }
}
