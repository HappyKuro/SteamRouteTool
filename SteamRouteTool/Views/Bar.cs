using System;
using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Metadata;
using Avalonia.Media;
using SteamRouteTool.Models;

namespace SteamRouteTool.Views;

/// <summary>A rounded bar that is partly filled, for latency and progress.</summary>
[PseudoClasses(":good", ":fair", ":poor")]
internal sealed class Bar : Control
{
    public static readonly StyledProperty<double> LengthProperty = AvaloniaProperty.Register<Bar, double>(nameof(Length));

    public static readonly StyledProperty<LatencyGrade> GradeProperty = AvaloniaProperty.Register<Bar, LatencyGrade>(nameof(Grade));

    public static readonly StyledProperty<IBrush?> FillProperty = AvaloniaProperty.Register<Bar, IBrush?>(nameof(Fill));

    public static readonly StyledProperty<IBrush?> TrackProperty = AvaloniaProperty.Register<Bar, IBrush?>(nameof(Track));

    static Bar()
    {
        AffectsRender<Bar>(LengthProperty, FillProperty, TrackProperty);
    }

    /// <summary>The part to fill, from 0 to 1.</summary>
    public double Length
    {
        get => GetValue(LengthProperty);
        set => SetValue(LengthProperty, value);
    }

    /// <summary>Available to styles as :good, :fair and :poor, which choose the colour.</summary>
    public LatencyGrade Grade
    {
        get => GetValue(GradeProperty);
        set => SetValue(GradeProperty, value);
    }

    public IBrush? Fill
    {
        get => GetValue(FillProperty);
        set => SetValue(FillProperty, value);
    }

    public IBrush? Track
    {
        get => GetValue(TrackProperty);
        set => SetValue(TrackProperty, value);
    }

    public override void Render(DrawingContext context)
    {
        (double width, double height) = (Bounds.Width, Bounds.Height);
        double radius = height / 2;
        context.DrawRectangle(Track, null, new Rect(0, 0, width, height), radius, radius);
        if (Length <= 0) return;

        // Never shorter than it is high, or the rounded ends would turn into a sliver.
        double filled = Math.Max(height, width * Math.Min(1, Length));
        context.DrawRectangle(Fill, null, new Rect(0, 0, filled, height), radius, radius);
    }

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);
        if (change.Property != GradeProperty) return;

        PseudoClasses.Set(":good", Grade == LatencyGrade.Good);
        PseudoClasses.Set(":fair", Grade == LatencyGrade.Fair);
        PseudoClasses.Set(":poor", Grade == LatencyGrade.Poor);
    }
}
