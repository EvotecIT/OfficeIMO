using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>How an error bar's length is calculated.</summary>
public enum OfficeChartErrorBarValueType {
    /// <summary>A fixed amount in value-axis units (<c>fixedVal</c>).</summary>
    Fixed,
    /// <summary>A percentage of each point's value (<c>percentage</c>).</summary>
    Percentage,
    /// <summary>A number of standard deviations around the series mean (<c>stdDev</c>).</summary>
    StandardDeviation,
    /// <summary>The standard error of the series values (<c>stdErr</c>).</summary>
    StandardError,
    /// <summary>Per-point amounts from plus and minus sources (<c>cust</c>).</summary>
    Custom
}

/// <summary>Which side of a value an error bar extends to.</summary>
public enum OfficeChartErrorBarType {
    /// <summary>Both the plus and the minus side (<c>both</c>).</summary>
    Both,
    /// <summary>Only the plus side (<c>plus</c>).</summary>
    Plus,
    /// <summary>Only the minus side (<c>minus</c>).</summary>
    Minus
}

/// <summary>The axis an error bar runs along.</summary>
public enum OfficeChartErrorBarDirection {
    /// <summary>Along the horizontal (x) values of a scatter or bubble chart (<c>x</c>).</summary>
    X,
    /// <summary>Along the value (y) axis (<c>y</c>).</summary>
    Y
}

/// <summary>Error bars of a chart series, as stored in the chart.</summary>
public sealed class OfficeChartErrorBars {
    /// <summary>Creates error bars to add to a chart series.</summary>
    /// <param name="valueType">How the bar length is calculated.</param>
    /// <param name="value">The fixed amount, percentage or number of standard deviations; not used by standard error and custom bars.</param>
    /// <param name="type">Which side of each value the bars extend to.</param>
    /// <param name="direction">The axis the bars run along; <see cref="OfficeChartErrorBarDirection.X"/> needs a scatter or bubble series.</param>
    /// <param name="endCap">Whether the bars end in caps.</param>
    /// <param name="plusReference">For custom bars, the worksheet range of the plus amounts, one cell per point.</param>
    /// <param name="minusReference">For custom bars, the worksheet range of the minus amounts, one cell per point.</param>
    /// <param name="color">Optional line colour.</param>
    /// <param name="width">Optional line width.</param>
    public OfficeChartErrorBars(OfficeChartErrorBarValueType valueType, double value = 1D,
        OfficeChartErrorBarType type = OfficeChartErrorBarType.Both, OfficeChartErrorBarDirection direction = OfficeChartErrorBarDirection.Y,
        bool endCap = true, string? plusReference = null, string? minusReference = null, OfficeColor? color = null, OfficeLength? width = null)
        : this(valueType, value, type, endCap, direction == OfficeChartErrorBarDirection.X, color: color, width: width?.ToPoints(),
            direction: direction, plusReference: plusReference, minusReference: minusReference) {
    }

    internal OfficeChartErrorBars(OfficeChartErrorBarValueType valueType, double amount, OfficeChartErrorBarType type,
        bool endCaps, bool alongCategoryAxis, IReadOnlyList<double>? plus = null, IReadOnlyList<double>? minus = null,
        OfficeColor? color = null, double? width = null, OfficeStrokeDashStyle? dashStyle = null,
        OfficeChartErrorBarDirection? direction = null, string? plusReference = null, string? minusReference = null) {
        ValueType = valueType;
        Value = amount;
        Type = type;
        EndCap = endCaps;
        AlongCategoryAxis = alongCategoryAxis;
        PlusValues = plus;
        MinusValues = minus;
        Color = color;
        WidthPoints = width;
        DashStyle = dashStyle;
        Direction = direction ?? (alongCategoryAxis ? OfficeChartErrorBarDirection.X : OfficeChartErrorBarDirection.Y);
        PlusReference = plusReference;
        MinusReference = minusReference;
    }

    /// <summary>How the bar length is calculated.</summary>
    public OfficeChartErrorBarValueType ValueType { get; }
    /// <summary>The fixed amount, percentage or number of standard deviations; not used by standard error and custom bars.</summary>
    public double Value { get; }
    /// <summary>Which side of each value the bars extend to.</summary>
    public OfficeChartErrorBarType Type { get; }
    /// <summary>The axis the bars run along.</summary>
    public OfficeChartErrorBarDirection Direction { get; }
    /// <summary>Whether the bars end in caps.</summary>
    public bool EndCap { get; }
    /// <summary>Whether the bars run along the x (category or horizontal value) axis of a scatter chart.</summary>
    internal bool AlongCategoryAxis { get; }
    /// <summary>The cached custom plus amounts, when the bars are custom and the chart stores them.</summary>
    public IReadOnlyList<double>? PlusValues { get; }
    /// <summary>The cached custom minus amounts, when the bars are custom and the chart stores them.</summary>
    public IReadOnlyList<double>? MinusValues { get; }
    /// <summary>The worksheet reference of the custom plus amounts, when they come from cells.</summary>
    public string? PlusReference { get; }
    /// <summary>The worksheet reference of the custom minus amounts, when they come from cells.</summary>
    public string? MinusReference { get; }
    /// <summary>The line colour, when the bars set one.</summary>
    public OfficeColor? Color { get; }
    internal double? WidthPoints { get; }
    /// <summary>The line width, when the bars set one.</summary>
    public OfficeLength? Width => WidthPoints.HasValue ? OfficeLength.Points(WidthPoints.Value) : null;
    /// <summary>The line dash style, when the bars set one.</summary>
    public OfficeStrokeDashStyle? DashStyle { get; }

    /// <summary>
    /// Resolves the drawn span for one point, as Office does: percentage and fixed bars surround the value,
    /// standard error uses the series' standard error, and standard deviation bars are centred on the series mean.
    /// </summary>
    internal bool TryGetSpan(IReadOnlyList<double> values, int index, double value, out double center, out double low, out double high) {
        center = value;
        low = high = value;
        double plus, minus;
        switch (ValueType) {
            case OfficeChartErrorBarValueType.Fixed:
                plus = minus = Math.Abs(Value);
                break;
            case OfficeChartErrorBarValueType.Percentage:
                plus = minus = Math.Abs(value * Value / 100D);
                break;
            case OfficeChartErrorBarValueType.StandardError:
            case OfficeChartErrorBarValueType.StandardDeviation:
                SeriesStatistics statistics = GetStatistics(values);
                if (statistics.Count < 2) return false;
                if (ValueType == OfficeChartErrorBarValueType.StandardError) {
                    plus = minus = Math.Sqrt(statistics.Squares / (statistics.Count * (statistics.Count - 1D)));
                } else {
                    center = statistics.Mean;
                    low = high = statistics.Mean;
                    plus = minus = Math.Abs(Value) * Math.Sqrt(statistics.Squares / (statistics.Count - 1D));
                }
                break;
            default:
                plus = PlusValues != null && index < PlusValues.Count ? PlusValues[index] : 0D;
                minus = MinusValues != null && index < MinusValues.Count ? MinusValues[index] : 0D;
                break;
        }
        if (double.IsNaN(plus) || double.IsInfinity(plus) || double.IsNaN(minus) || double.IsInfinity(minus)) return false;
        if (Type != OfficeChartErrorBarType.Minus) high = center + plus;
        if (Type != OfficeChartErrorBarType.Plus) low = center - minus;
        return true;
    }

    // Drawing and axis scaling ask for every point's span with the same value list, so the series statistics are
    // kept for the last list seen instead of being recomputed per point.
    private SeriesStatistics? _statistics;

    private SeriesStatistics GetStatistics(IReadOnlyList<double> values) {
        SeriesStatistics? cached = _statistics;
        if (cached != null && ReferenceEquals(cached.Values, values) && cached.Values.Count == values.Count) return cached;
        int count = 0;
        double sum = 0D;
        foreach (double value in values) {
            if (double.IsNaN(value) || double.IsInfinity(value)) continue;
            count++;
            sum += value;
        }
        double mean = count == 0 ? 0D : sum / count;
        double squares = 0D;
        if (count > 0) {
            foreach (double value in values) {
                if (double.IsNaN(value) || double.IsInfinity(value)) continue;
                squares += (value - mean) * (value - mean);
            }
        }
        var statistics = new SeriesStatistics(values, count, mean, squares);
        _statistics = statistics;
        return statistics;
    }

    private sealed class SeriesStatistics {
        internal SeriesStatistics(IReadOnlyList<double> values, int count, double mean, double squares) {
            Values = values;
            Count = count;
            Mean = mean;
            Squares = squares;
        }

        internal IReadOnlyList<double> Values { get; }
        internal int Count { get; }
        internal double Mean { get; }
        internal double Squares { get; }
    }
}
