using OfficeIMO.Drawing;

namespace OfficeIMO;

public sealed partial record OfficeChartLayout {
    private int _barGapWidthPercent = OfficeTheme.Default.ChartStyle.BarGapPercent;
    private int _barOverlapPercent;
    private OfficeLength? _highLowLineWidth;

    /// <summary>Native plot details without a public setting; null for charts that were not read from a file.</summary>
    internal OfficeChartPlotDetails? PlotDetails { get; init; }

    /// <summary>Whether the legend lists the points of the only series, each with its own look.</summary>
    internal bool ListsPointsInLegend { get; init; }

    /// <summary>Whether the data labels of a bubble chart contain the bubble sizes.</summary>
    internal bool ShowDataLabelBubbleSizes { get; init; }

    /// <summary>Whether the data labels of a bubble chart contain the legend key.</summary>
    internal bool ShowDataLabelLegendKeys { get; init; }

    /// <summary>The labels of a bubble chart that differ from the settings of this layout, by series and point. A null point stands for the series.</summary>
    internal IReadOnlyDictionary<(int Series, int? Point), OfficeChartLabelSettings>? DataLabelOverrides { get; init; }

    /// <summary>The gap between bar clusters as a percentage of one bar's width, from 0 to 500. New charts use the shared theme; imported Office charts without a value use 150.</summary>
    public int BarGapWidthPercent {
        get => _barGapWidthPercent;
        init {
            if (value < 0 || value > 500) throw new ArgumentOutOfRangeException(nameof(BarGapWidthPercent), "Bar gap width must be from 0 to 500 percent.");
            _barGapWidthPercent = value;
        }
    }

    /// <summary>How far bars in a cluster overlap, from -100 (a full bar apart) to 100 (fully overlapped).</summary>
    /// <remarks>Stacked bars always overlap fully; this value applies to clustered bars.</remarks>
    public int BarOverlapPercent {
        get => _barOverlapPercent;
        init {
            if (value < -100 || value > 100) throw new ArgumentOutOfRangeException(nameof(BarOverlapPercent), "Bar overlap must be from -100 to 100 percent.");
            _barOverlapPercent = value;
        }
    }

    /// <summary>Whether line and area points sit on the category tick marks (OOXML <c>midCat</c>)
    /// rather than in the middle of each category (OOXML <c>between</c>, the default).</summary>
    public bool CategoryPointsOnTickMarks { get; init; }

    /// <summary>Whether a vertical line joins the highest and lowest line-series value in each category.</summary>
    public bool ShowHighLowLines { get; init; }

    /// <summary>The high-low line colour, or null for the chart text colour.</summary>
    public OfficeColor? HighLowLineColor { get; init; }

    /// <summary>The high-low line width, or null for 0.75 points. Must be greater than zero and at most 1584 points.</summary>
    public OfficeLength? HighLowLineWidth {
        get => _highLowLineWidth;
        init {
            OfficeChartStyleBounds.ValidateLineWidth(value, nameof(HighLowLineWidth));
            _highLowLineWidth = value;
        }
    }
}
