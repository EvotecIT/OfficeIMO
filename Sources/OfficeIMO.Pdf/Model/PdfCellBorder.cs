namespace OfficeIMO.Pdf;

internal enum PdfCellBorderPriority { Table, Cell }

/// <summary>
/// Describes an override border for a single table cell.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfCellBorder {
    private global::OfficeIMO.OfficeLength _width = global::OfficeIMO.OfficeLength.Points(0.5);
    private global::OfficeIMO.OfficeColor? _color = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.8, 0.8, 0.8);
    private OfficeIMO.Drawing.OfficeStrokeDashStyle _dashStyle;
    private PdfCellBorderLineStyle _lineStyle;
    private PdfCellBorderSide? _uniformSide;
    private PdfCellBorderSide? _topBorder;
    private PdfCellBorderSide? _rightBorder;
    private PdfCellBorderSide? _bottomBorder;
    private PdfCellBorderSide? _leftBorder;
    private PdfCellBorderSide? _diagonalUpBorder;
    private PdfCellBorderSide? _diagonalDownBorder;

    /// <summary>Border color. Set to null or use a zero width to suppress the border.</summary>
    public global::OfficeIMO.OfficeColor? Color { get => _color; set { _color = value; _uniformSide = null; } }

    /// <summary>Border stroke width as a physical length.</summary>
    public global::OfficeIMO.OfficeLength Width {
        get => _width;
        set {
            if (value.ToPoints() < 0 || double.IsNaN(value.ToPoints()) || double.IsInfinity(value.ToPoints())) {
                throw new System.ArgumentException("Table cell border widths must be non-negative finite values.", nameof(Width));
            }

            _width = value;
            _uniformSide = null;
        }
    }

    /// <summary>Border stroke dash style used by sides without an explicit side override.</summary>
    public OfficeIMO.Drawing.OfficeStrokeDashStyle DashStyle { get => _dashStyle; set { _dashStyle = value; _uniformSide = null; } }

    /// <summary>Border line style used by sides without an explicit side override.</summary>
    public PdfCellBorderLineStyle LineStyle { get => _lineStyle; set { _lineStyle = value; _uniformSide = null; } }

    /// <summary>Prepared document cells can retain all border paint inside their allocated box.</summary>
    internal bool PaintInsideFrame { get; set; }

    /// <summary>Insets a separate cell's top paint when its text shares a larger row margin.</summary>
    internal double PaintTopInset { get; set; }

    /// <summary>Optional top border override. When set, it overrides the shared color and width for this side.</summary>
    public PdfCellBorderSide? TopBorder {
        get => _topBorder?.Clone();
        set => _topBorder = value?.Clone();
    }

    /// <summary>Optional right border override. When set, it overrides the shared color and width for this side.</summary>
    public PdfCellBorderSide? RightBorder {
        get => _rightBorder?.Clone();
        set => _rightBorder = value?.Clone();
    }

    /// <summary>Optional bottom border override. When set, it overrides the shared color and width for this side.</summary>
    public PdfCellBorderSide? BottomBorder {
        get => _bottomBorder?.Clone();
        set => _bottomBorder = value?.Clone();
    }

    /// <summary>Optional left border override. When set, it overrides the shared color and width for this side.</summary>
    public PdfCellBorderSide? LeftBorder {
        get => _leftBorder?.Clone();
        set => _leftBorder = value?.Clone();
    }

    /// <summary>Optional diagonal-up border override. The diagonal-up line runs from the bottom-left corner to the top-right corner.</summary>
    public PdfCellBorderSide? DiagonalUpBorder {
        get => _diagonalUpBorder?.Clone();
        set => _diagonalUpBorder = value?.Clone();
    }

    /// <summary>Optional diagonal-down border override. The diagonal-down line runs from the top-left corner to the bottom-right corner.</summary>
    public PdfCellBorderSide? DiagonalDownBorder {
        get => _diagonalDownBorder?.Clone();
        set => _diagonalDownBorder = value?.Clone();
    }

    // The side drawn where no side of its own is set: built once, not for every side of every painted cell.
    // Readers never change it, and setting any property it copies discards it.
    internal PdfCellBorderSide? UniformSide => !_color.HasValue || _width.ToPoints() <= 0 ? null
        : _uniformSide ??= new PdfCellBorderSide { Color = _color.Value, Width = _width, DashStyle = _dashStyle, LineStyle = _lineStyle };

    internal PdfCellBorderSide? TopBorderSnapshot => _topBorder;
    internal PdfCellBorderSide? RightBorderSnapshot => _rightBorder;
    internal PdfCellBorderSide? BottomBorderSnapshot => _bottomBorder;
    internal PdfCellBorderSide? LeftBorderSnapshot => _leftBorder;
    internal PdfCellBorderSide? DiagonalUpBorderSnapshot => _diagonalUpBorder;
    internal PdfCellBorderSide? DiagonalDownBorderSnapshot => _diagonalDownBorder;

    /// <summary>Whether to draw the top side of the cell border.</summary>
    public bool Top { get; set; } = true;

    /// <summary>Whether to draw the right side of the cell border.</summary>
    public bool Right { get; set; } = true;

    /// <summary>Whether to draw the bottom side of the cell border.</summary>
    public bool Bottom { get; set; } = true;

    /// <summary>Whether to draw the left side of the cell border.</summary>
    public bool Left { get; set; } = true;

    /// <summary>Whether to draw the diagonal-up line from bottom-left to top-right.</summary>
    public bool DiagonalUp { get; set; }

    /// <summary>Whether to draw the diagonal-down line from top-left to bottom-right.</summary>
    public bool DiagonalDown { get; set; }

    /// <summary>Zero-based row segments to omit from the right side of a vertically merged cell.</summary>
    public System.Collections.Generic.ISet<int>? HiddenRightRowSegments { get; set; }

    /// <summary>Zero-based row segments to omit from the left side of a vertically merged cell.</summary>
    public System.Collections.Generic.ISet<int>? HiddenLeftRowSegments { get; set; }

    /// <summary>Zero-based column segments to omit from the top side of a horizontally merged cell.</summary>
    public System.Collections.Generic.ISet<int>? HiddenTopColumnSegments { get; set; }

    /// <summary>Zero-based column segments to omit from the bottom side of a horizontally merged cell.</summary>
    public System.Collections.Generic.ISet<int>? HiddenBottomColumnSegments { get; set; }

    /// <summary>Source precedence for collapsed borders resolved on each physical page.</summary>
    internal PdfCellBorderPriority TopPriority { get; set; }
    internal PdfCellBorderPriority BottomPriority { get; set; }

    internal bool HasHiddenSegments =>
        HiddenRightRowSegments?.Count > 0 || HiddenLeftRowSegments?.Count > 0 ||
        HiddenTopColumnSegments?.Count > 0 || HiddenBottomColumnSegments?.Count > 0;

    /// <summary>Creates a deep copy of this border style.</summary>
    public PdfCellBorder Clone() => new PdfCellBorder {
        Color = Color,
        Width = Width,
        TopBorder = _topBorder,
        RightBorder = _rightBorder,
        BottomBorder = _bottomBorder,
        LeftBorder = _leftBorder,
        DiagonalUpBorder = _diagonalUpBorder,
        DiagonalDownBorder = _diagonalDownBorder,
        DashStyle = DashStyle,
        LineStyle = LineStyle,
        PaintInsideFrame = PaintInsideFrame,
        PaintTopInset = PaintTopInset,
        Top = Top,
        Right = Right,
        Bottom = Bottom,
        Left = Left,
        DiagonalUp = DiagonalUp,
        DiagonalDown = DiagonalDown,
        HiddenRightRowSegments = HiddenRightRowSegments == null ? null : new System.Collections.Generic.HashSet<int>(HiddenRightRowSegments),
        HiddenLeftRowSegments = HiddenLeftRowSegments == null ? null : new System.Collections.Generic.HashSet<int>(HiddenLeftRowSegments),
        HiddenTopColumnSegments = HiddenTopColumnSegments == null ? null : new System.Collections.Generic.HashSet<int>(HiddenTopColumnSegments),
        HiddenBottomColumnSegments = HiddenBottomColumnSegments == null ? null : new System.Collections.Generic.HashSet<int>(HiddenBottomColumnSegments),
        TopPriority = TopPriority,
        BottomPriority = BottomPriority
    };

    /// <summary>The same border with its left and right sides changed over, for a cell over <paramref name="columnSpan"/> columns.</summary>
    internal PdfCellBorder MirrorSides(int columnSpan) {
        PdfCellBorder border = Clone();
        (border._leftBorder, border._rightBorder) = (_rightBorder, _leftBorder);
        (border.Left, border.Right) = (Right, Left);
        (border.HiddenLeftRowSegments, border.HiddenRightRowSegments) = (border.HiddenRightRowSegments, border.HiddenLeftRowSegments);
        border.HiddenTopColumnSegments = Mirror(HiddenTopColumnSegments);
        border.HiddenBottomColumnSegments = Mirror(HiddenBottomColumnSegments);
        return border;

        System.Collections.Generic.HashSet<int>? Mirror(System.Collections.Generic.ISet<int>? segments) => segments == null ? null
            : new System.Collections.Generic.HashSet<int>(segments.Select(segment => columnSpan - 1 - segment));
    }
}
