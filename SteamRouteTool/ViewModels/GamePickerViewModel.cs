using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using SteamRouteTool.Models;

namespace SteamRouteTool.ViewModels;

/// <summary>A game in the picker.</summary>
internal sealed record GameChoice(SteamGame Game, bool IsCurrent);

/// <summary>The menu for switching games: a few shortcuts, plus a box for any other app ID.</summary>
internal sealed class GamePickerViewModel : ObservableObject
{
    private readonly Func<SteamGame> _getCurrent;
    private readonly Func<SteamGame, Task> _open;
    private bool _isOpen;
    private string _appIdText = "";
    private string? _error;

    /// <param name="getCurrent">Returns the game that is open now.</param>
    /// <param name="open">Opens the game the user picked.</param>
    public GamePickerViewModel(Func<SteamGame> getCurrent, Func<SteamGame, Task> open)
    {
        _getCurrent = getCurrent;
        _open = open;
        Choose = Command.On<GameChoice>(choice => CloseAndOpenAsync(choice.Game));
        ChooseAppId = new Command(ChooseAppIdAsync);
    }

    public Command Choose { get; }

    public Command ChooseAppId { get; }

    public bool IsOpen
    {
        get => _isOpen;
        set
        {
            if (!Set(ref _isOpen, value) || !value) return;

            AppIdText = "";
            Raise(nameof(Choices));
        }
    }

    /// <summary>The known games, and the current one if it is not among them.</summary>
    public IReadOnlyList<GameChoice> Choices
    {
        get
        {
            SteamGame current = _getCurrent();
            IEnumerable<SteamGame> games = SteamGame.Known.Contains(current)
                ? SteamGame.Known
                : SteamGame.Known.Append(current);

            return games.Select(game => new GameChoice(game, game == current)).ToList();
        }
    }

    public string AppIdText
    {
        get => _appIdText;
        set
        {
            if (Set(ref _appIdText, value)) Error = null;
        }
    }

    /// <summary>What is wrong with the typed app ID, or null.</summary>
    public string? Error
    {
        get => _error;
        private set => Set(ref _error, value);
    }

    public async Task ChooseAppIdAsync()
    {
        if (SteamGame.TryParseAppId(AppIdText, out int appId))
        {
            await CloseAndOpenAsync(SteamGame.FromAppId(appId));
        }
        else
        {
            Error = "Enter a number such as 440, or paste a store link.";
        }
    }

    private Task CloseAndOpenAsync(SteamGame game)
    {
        IsOpen = false;
        return _open(game);
    }
}
