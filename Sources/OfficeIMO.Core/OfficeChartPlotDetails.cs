using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>Native line and marker details of one series that the static renderer draws.</summary>
internal sealed record OfficeSeriesLineDetails(bool Smooth, bool UnfilledMarkers, bool HideMarkerOutlines, bool AutomaticWidth = false);

/// <summary>Which points a pie-of-pie or bar-of-pie chart moves to its second plot.</summary>
internal enum OfficeChartSecondPlotSplit { Automatic, Position, Percent, Value, Custom }

/// <summary>The second plot of a pie-of-pie or bar-of-pie chart.</summary>
internal sealed record OfficeChartSecondPlot(bool Bars, OfficeChartSecondPlotSplit Split, double SplitAt,
    IReadOnlyList<int> CustomPoints, int GapWidthPercent, int SizePercent, bool ShowConnectors, OfficeChartPointStyle? Connector,
    OfficeChartPointStyle? CombinedSlice = null) {
    /// <summary>The value positions drawn in the second plot, in source order.</summary>
    internal IReadOnlyList<int> SelectPoints(IReadOnlyList<double> values) {
        int count = values.Count;
        // Scaled by the largest slice, so the sum of very large values stays finite.
        double largest = values.Where(IsSlice).DefaultIfEmpty(1D).Max();
        double total = values.Where(IsSlice).Sum(value => value / largest);
        IEnumerable<int> points = Enumerable.Range(0, count);
        switch (Split) {
            case OfficeChartSecondPlotSplit.Percent: points = points.Where(index => IsSlice(values[index]) && values[index] / largest / total * 100D < SplitAt); break;
            case OfficeChartSecondPlotSplit.Value: points = points.Where(index => IsSlice(values[index]) && values[index] < SplitAt); break;
            case OfficeChartSecondPlotSplit.Custom: points = points.Where(CustomPoints.Contains); break;
            default:
                int last = Split == OfficeChartSecondPlotSplit.Position ? (int)Math.Max(0D, Math.Min(count, SplitAt)) : (count + 2) / 3;
                points = points.Skip(count - last);
                break;
        }
        return points.ToArray();
    }

    private static bool IsSlice(double value) => value > 0D && !double.IsInfinity(value);
}

/// <summary>Bars between the first and last line series of each category.</summary>
internal sealed record OfficeChartUpDownBars(int GapWidthPercent, OfficeChartPointStyle Up, OfficeChartPointStyle Down);

/// <summary>Chart-wide native plot details that only the readers set and only the static renderer draws.</summary>
internal sealed record OfficeChartPlotDetails {
    /// <summary>The lines and bars of the chart groups on the secondary axes; the ones below belong to the primary axes.</summary>
    internal OfficeChartPlotDetails? Secondary { get; init; }

    /// <summary>The details of the chart groups on one pair of axes.</summary>
    internal OfficeChartPlotDetails? ForAxisGroup(OfficeChartAxisGroup? group) => group == OfficeChartAxisGroup.Secondary ? Secondary : this;

    /// <summary>Lines from the highest line-series point of each category to the category axis.</summary>
    internal OfficeChartPointStyle? LineDropLines { get; init; }

    /// <summary>Lines from the highest area-series point of each category to the category axis.</summary>
    internal OfficeChartPointStyle? AreaDropLines { get; init; }

    /// <summary>Lines that join each stacked series from one bar to the next.</summary>
    internal OfficeChartPointStyle? SeriesLines { get; init; }

    internal OfficeChartUpDownBars? UpDownBars { get; init; }

    internal OfficeChartSecondPlot? SecondPlot { get; init; }

    /// <summary>Whether automatic value axes use Office's intervals.</summary>
    internal bool OfficeAxisSteps { get; init; }

    /// <summary>The most intervals an automatic horizontal value axis gets, set while the chart is rendered.</summary>
    internal int? MaximumHorizontalIntervals { get; init; }

    /// <summary>The most intervals an automatic vertical value axis gets, set while the chart is rendered.</summary>
    internal int? MaximumVerticalIntervals { get; init; }
}
