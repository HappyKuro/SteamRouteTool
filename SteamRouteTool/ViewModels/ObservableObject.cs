using System.Collections.Generic;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace SteamRouteTool.ViewModels;

/// <summary>Tells the view when a property has a new value.</summary>
internal abstract class ObservableObject : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;

    /// <summary>Stores a value and announces it. Returns false when nothing changed.</summary>
    protected bool Set<T>(ref T field, T value, [CallerMemberName] string? property = null)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return false;

        field = value;
        Raise(property);
        return true;
    }

    /// <summary>Announces properties whose value is computed from something that changed.</summary>
    protected void Raise(params string?[] properties)
    {
        foreach (string? property in properties)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(property));
        }
    }
}
