namespace OfficeIMO.Pdf;

/// <summary>
/// Describes a proportional visual bar drawn inside a table cell, behind the cell text.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfCellDataBar {
    private double _ratio;
    private double _startRatio;

    /// <summary>Fill color used for the data bar.</summary>
    public global::OfficeIMO.OfficeColor Color { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.9D, 0.9D, 0.9D);

    /// <summary>The color the bar fades to, or null for a bar of one color.</summary>
    internal global::OfficeIMO.OfficeColor? EndColor { get; set; }

    /// <summary>Whether the bar fades from right to left.</summary>
    internal bool FadesLeft { get; set; }

    /// <summary>The space between the bar and the edges of its cell in points, or null for the padding of the cell.</summary>
    internal (double Left, double Top, double Right, double Bottom)? Margins { get; set; }

    /// <summary>The color of a border inside the edges of the bar, or null for none.</summary>
    internal global::OfficeIMO.OfficeColor? BorderColor { get; set; }

    /// <summary>Where a dashed axis as high as the cell stands, as a fraction of the cell content width, or null for none.</summary>
    internal double? AxisRatio { get; set; }

    internal global::OfficeIMO.OfficeColor AxisColor { get; set; }

    /// <summary>The width of the border and the axis in points.</summary>
    internal double LineWidth { get; set; } = 0.96D;

    /// <summary>Filled width as a 0..1 fraction of the cell content width.</summary>
    public double Ratio {
        get => _ratio;
        set {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0 || value > 1) {
                throw new ArgumentOutOfRangeException(nameof(Ratio), "PDF table data bar ratio must be a finite value between 0 and 1.");
            }

            _ratio = value;
        }
    }

    /// <summary>Horizontal start position as a 0..1 fraction of the cell content width.</summary>
    public double StartRatio {
        get => _startRatio;
        set {
            if (double.IsNaN(value) || double.IsInfinity(value) || value < 0 || value > 1) {
                throw new ArgumentOutOfRangeException(nameof(StartRatio), "PDF table data bar start ratio must be a finite value between 0 and 1.");
            }

            _startRatio = value;
        }
    }

    /// <summary>Creates a deep copy of this data bar.</summary>
    public PdfCellDataBar Clone() {
        return new PdfCellDataBar {
            Color = Color,
            EndColor = EndColor,
            FadesLeft = FadesLeft,
            Margins = Margins,
            BorderColor = BorderColor,
            AxisRatio = AxisRatio,
            AxisColor = AxisColor,
            LineWidth = LineWidth,
            Ratio = Ratio,
            StartRatio = StartRatio
        };
    }
}
