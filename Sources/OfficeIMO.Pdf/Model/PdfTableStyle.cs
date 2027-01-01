namespace OfficeIMO.Pdf;

/// <summary>
/// Describes visual and layout options for table rendering.
/// Attach an instance to a table block or use the presets in <see cref="PdfTableStyles"/>.
/// </summary>
public sealed partial class PdfTableStyle {
    private OfficeAlignment _captionAlign = OfficeAlignment.Start;
    // As authored: Start and End follow the direction the table is laid out in.
    private System.Collections.Generic.List<OfficeAlignment>? _logicalAlignments;
    private System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>? _logicalCellAlignments;
    private System.Collections.Generic.List<OfficeAlignment>? _alignments;
    private System.Collections.Generic.List<OfficeTextVerticalAlignment>? _verticalAlignments;
    private System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>? _columnWidths;
    private System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>? _columnMinWidths;
    private System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>? _columnMaxWidths;
    private System.Collections.Generic.List<double>? _columnWidthWeights;
    private System.Collections.Generic.List<global::OfficeIMO.OfficeColor?>? _bodyColumnFills;
    private System.Collections.Generic.Dictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? _cellFills;
    private System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellDataBar>? _cellDataBars;
    private System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellIcon>? _cellIcons;
    private System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellBorder>? _cellBorders;
    private System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellPadding>? _cellPaddings;
    private System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>? _cellAlignments;
    private System.Collections.Generic.Dictionary<(int Row, int Column), OfficeTextVerticalAlignment>? _cellVerticalAlignments;
    private System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>? _rowMinHeights;
    private System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>? _fixedRowHeights;
    private System.Collections.Generic.List<bool?>? _rowAllowBreakAcrossPages;
    private System.Collections.Generic.List<bool>? _rowPageBreakBefore;
    private global::OfficeIMO.OfficeLength _borderWidth = global::OfficeIMO.OfficeLength.Points(0.5);
    private global::OfficeIMO.OfficeLength _cornerRadius;
    private global::OfficeIMO.OfficeLength _rowSeparatorWidth;
    private global::OfficeIMO.OfficeLength _headerSeparatorWidth;
    private global::OfficeIMO.OfficeLength _footerSeparatorWidth;
    private int _headerRowCount = 1;
    private int _footerRowCount;
    private int? _repeatHeaderRowCount;
    private int _minimumBodyRowsOnFirstPage = 2;
    private int _minimumBodyRowsOnLastPage = 2;
    private global::OfficeIMO.OfficeLength? _cellPaddingLeft;
    private global::OfficeIMO.OfficeLength? _cellPaddingRight;
    private global::OfficeIMO.OfficeLength? _cellPaddingTop;
    private global::OfficeIMO.OfficeLength? _cellPaddingBottom;
    private global::OfficeIMO.OfficeLength _cellSpacing;
    private global::OfficeIMO.OfficeLength _minRowHeight;
    private global::OfficeIMO.OfficeLength _spacingBefore;
    private global::OfficeIMO.OfficeLength _pageContinuationSpacingBefore;
    private global::OfficeIMO.OfficeLength? _captionFontSize;
    private global::OfficeIMO.OfficeLength _captionSpacingAfter = global::OfficeIMO.OfficeLength.Points(4);
    private global::OfficeIMO.OfficeLength _spacingAfter;
    private global::OfficeIMO.OfficeLength _rowBaselineOffset;
    private global::OfficeIMO.OfficeLength? _preferredWidth;
    private global::OfficeIMO.OfficeLength? _maxWidth;
    private global::OfficeIMO.OfficeLength? _fontSize;
    private double? _lineHeight;
    private global::OfficeIMO.OfficeLength? _headerFontSize;
    private global::OfficeIMO.OfficeLength? _footerFontSize;
    private global::OfficeIMO.OfficeLength? _minimumShrinkFontSize;

    /// <summary>Color of the table borders and cell grid lines. Set to null to hide borders.</summary>
    public global::OfficeIMO.OfficeColor? BorderColor { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.8, 0.8, 0.8);
    /// <summary>
    /// Whether the table advances the vertical flow cursor. Set to false for a positioned table
    /// that overlays the following flow; the table is still drawn at the current cursor position.
    /// </summary>
    public bool ConsumesVerticalFlow { get; set; } = true;
    /// <summary>Document adapters can retain glyph positions while containing their painting in the cell.</summary>
    internal bool ClipTextToCellBounds { get; set; }
    /// <summary>Drops the horizontal padding of a column narrower than it, as Word does for thin spacer columns, instead of rejecting the table.</summary>
    internal bool DropPaddingInNarrowColumns { get; set; }
    /// <summary>Cells too narrow for the double borders beside their text, which then starts over the border.</summary>
    internal System.Collections.Generic.HashSet<(int Row, int Column)>? CellsNarrowerThanBorders { get; set; }
    internal bool PreservePartialCellLines { get; set; }
    /// <summary>Paints the visible part of a line that a fixed-height row is too low for, as Word does, instead of leaving the line out.</summary>
    internal bool PreservePartialFixedRowLines { get; set; }
    internal bool PreservesPartialLinesInRow(int row) => PreservePartialCellLines ||
        PreservePartialFixedRowLines && FixedRowHeights != null && row < FixedRowHeights.Count && FixedRowHeights[row].HasValue;
    /// <summary>Gives the height a row-spanning cell needs beyond its rows to the last of them, as Word does, instead of sharing it out.</summary>
    internal bool GrowLastSpannedRow { get; set; }
    /// <summary>
    /// Lets a row taller than a page start a new page, as Word does, instead of rejecting the table: a set height is cut
    /// to the page, a row that may not split splits after all, and header rows that fill a page are not repeated.
    /// </summary>
    internal bool FitRowsToPage { get; set; }

    /// <summary>Paints the two lines of a double left or right table border around the column edge, as between columns.</summary>
    internal bool CenterOuterBorderPairs { get; set; }
    /// <summary>The full height of rows that were cut to their page but run past the bottom of its text area, as Word draws them.</summary>
    internal System.Collections.Generic.IReadOnlyList<double?>? RowOverflowHeights { get; set; }
    /// <summary>What the frame around the table takes from the height that its rows have on a page.</summary>
    internal PdfTableFramePadding? FramePadding { get; set; }
    /// <summary>The rows that stay on one page with the row after them.</summary>
    internal System.Collections.Generic.IReadOnlyList<bool>? RowKeepWithNext { get; set; }
    /// <summary>Document adapters center the complete line boxes, including their line spacing, as the source application does.</summary>
    internal bool CentersCompleteLineBoxes { get; set; }
    /// <summary>Where the lines of single cells of a canvas table stand, for spreadsheets.</summary>
    internal System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), PdfCellLinePlacement>? CellLinePlacements { get; set; }
    /// <summary>
    /// Document adapters can measure cell margins from the inner edge of the border
    /// paint and retain clearance from neighboring cell borders.
    /// </summary>
    internal bool CellPaddingFromBorderInterior { get; set; }
    /// <summary>
    /// Continues rows and merged cells on the next page as Word 2013 and later layout does: the rest of a split row below
    /// repeated header rows has the clearance of its own top border only, not that of the line under the header, and a
    /// paragraph of a merged cell moves on whole when the space after it does not fit.
    /// </summary>
    internal bool UsesWord2013TableLayout { get; set; }
    /// <summary>Resolves source cell rules against inherited rules at physical row boundaries.</summary>
    internal bool CollapseHorizontalCellBorders { get; set; }
    /// <summary>The lines that close and open the table where a page ends, or null where they are the lines between the rows.</summary>
    internal PdfTableBreakBorders? BreakBorders { get; set; }
    /// <summary>The row that opens the current page, on a prepared copy of a style with <see cref="BreakBorders"/>.</summary>
    internal int? BreakRow { get; private set; }
    /// <summary>Prepared inside-frame cells retain the vertical margin clip after their border insets are resolved.</summary>
    internal bool CellTextClipIncludesVerticalPadding { get; set; }
    /// <summary>Imported fixed grids compress the width above each physical cell minimum.</summary>
    internal bool CompressFixedColumnsAboveMinimums { get; set; }

    /// <summary>Document adapters can retain a perimeter independent of the cell borders.</summary>
    internal PdfTableBorderFrame? BorderFrame { get; set; }

    /// <summary>
    /// Expands an authored automatic table width only for content that cannot
    /// wrap within the preferred grid, rather than for the unwrapped line width.
    /// </summary>
    internal bool AutoFitWidthUsesContentMinimum { get; set; }
    /// <summary>The authored widths from which layout fits an imported automatic table. Other width settings then have no effect.</summary>
    internal PdfAutomaticColumnFit? AutomaticColumnFit { get; set; }
    /// <summary>
    /// Captured absolute source preferences remain the compression basis when
    /// their complete grid exceeds an explicit width limit. Normal AutoFit
    /// content allocation remains active while that source budget fits.
    /// </summary>
    internal bool PreserveAuthoredPreferencesAtWidthLimit { get; set; }
    /// <summary>Document adapters can size an explicit automatic grid that has no positive authored width from its content minimum.</summary>
    internal bool AutoFitUnspecifiedWidthToContent { get; set; }

    // Source-relative constraints are resolved only after the containing cell's
    // actual inner frame has been selected by the shared column owner.
    internal double? PreferredWidthFraction { get; set; }
    internal double? MaxWidthFraction { get; set; }
    internal double FrameWidthAdjustment { get; set; }
    /// <summary>
    /// Converts a resolved source-relative frame width into grid width after
    /// percentage scaling, for example when the source width includes its own spacing.
    /// </summary>
    internal double ResolvedWidthAdjustment { get; set; }
    /// <summary>Authored automatic-column preferences remain distinct from their measured content minimums.</summary>
    internal System.Collections.Generic.List<double?>? AutoFitColumnPreferredWidthPoints { get; set; }

    /// <summary>
    /// When true, the column preferences only set proportions within a table width given as a percentage.
    /// If the longest words do not all fit, columns shrink together from that share or their longest word.
    /// </summary>
    internal bool AutoFitPreferencesShareTableWidth { get; set; }
    /// <summary>Source cells whose own absolute preference permits wrapped content instead of an unwrapped span preference.</summary>
    internal System.Collections.Generic.Dictionary<(int Row, int Column), double>? AutoFitCellPreferredWidthPoints { get; set; }
    /// <summary>Original imported percentage preferences; null columns share the remaining width.</summary>
    internal System.Collections.Generic.List<double?>? ImportedColumnWidthFractions { get; set; }

    /// <summary>
    /// The complete column grid that the source application stored with an automatic table, in points.
    /// It is that application's own fitting result, so it is used as it is while every column still holds its content.
    /// </summary>
    internal System.Collections.Generic.List<double>? StoredColumnWidths { get; set; }
    /// <summary>Whether the stored columns hold even where they pass the container or break a word.</summary>
    internal bool StoredColumnWidthsAreFinal { get; set; }
    /// <summary>Optional floating placement. A positioned table reserves space for surrounding text without advancing the flow cursor.</summary>
    public PdfTablePosition? Position { get; set; }
    /// <summary>Stroke width, as a physical length, for table borders and cell grid lines.</summary>
    public global::OfficeIMO.OfficeLength BorderWidth {
        get => _borderWidth;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(BorderWidth), "Table border width must be a non-negative finite value.");
            _borderWidth = value;
        }
    }
    /// <summary>
    /// Corner radius, as a physical length, for the table's outer box. Zero (the default) keeps square corners.
    /// The rounding is applied to the outer perimeter only: the top corners of the first row and the
    /// bottom corners of the last row are rounded, while interior grid lines stay straight. Cell fills
    /// and per-cell border overrides (for example an accent stripe or a top-accent bar) are clipped to
    /// the rounded outer box so they follow the curve instead of overrunning it. Most useful for
    /// single-row / single-cell tables such as callouts and stat cards.
    /// </summary>
    public global::OfficeIMO.OfficeLength CornerRadius {
        get => _cornerRadius;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(CornerRadius), "Table corner radius must be a non-negative finite value.");
            _cornerRadius = value;
        }
    }
    /// <summary>Background fill color for the header row. Set to null for no fill.</summary>
    public global::OfficeIMO.OfficeColor? HeaderFill { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.95, 0.95, 0.95);
    /// <summary>Background fill color for footer rows. Set to null for no fill.</summary>
    public global::OfficeIMO.OfficeColor? FooterFill { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.95, 0.95, 0.95);
    /// <summary>Optional alternating row fill color (applied to every other body row). Set to null to disable.</summary>
    public global::OfficeIMO.OfficeColor? BandedRowFill { get; set; } = global::OfficeIMO.OfficeColor.FromNormalizedRgb(0.98, 0.98, 0.98);
    /// <summary>Optional horizontal separator color drawn at the bottom of each table row. Set to null or zero width to disable.</summary>
    public global::OfficeIMO.OfficeColor? RowSeparatorColor { get; set; }
    /// <summary>Stroke width, as a physical length, for row separators.</summary>
    public global::OfficeIMO.OfficeLength RowSeparatorWidth {
        get => _rowSeparatorWidth;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(RowSeparatorWidth), "Table row separator width must be a non-negative finite value.");
            _rowSeparatorWidth = value;
        }
    }
    /// <summary>Optional horizontal separator color used below header rows. Falls back to <see cref="RowSeparatorColor"/> when null.</summary>
    public global::OfficeIMO.OfficeColor? HeaderSeparatorColor { get; set; }
    /// <summary>Optional stroke width, as a physical length, used below header rows. Falls back to <see cref="RowSeparatorWidth"/> when zero.</summary>
    public global::OfficeIMO.OfficeLength HeaderSeparatorWidth {
        get => _headerSeparatorWidth;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(HeaderSeparatorWidth), "Table header separator width must be a non-negative finite value.");
            _headerSeparatorWidth = value;
        }
    }
    /// <summary>Optional horizontal separator color used above footer rows. Falls back to <see cref="RowSeparatorColor"/> when null.</summary>
    public global::OfficeIMO.OfficeColor? FooterSeparatorColor { get; set; }
    /// <summary>Optional stroke width, as a physical length, used above footer rows. Falls back to <see cref="RowSeparatorWidth"/> when zero.</summary>
    public global::OfficeIMO.OfficeLength FooterSeparatorWidth {
        get => _footerSeparatorWidth;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(FooterSeparatorWidth), "Table footer separator width must be a non-negative finite value.");
            _footerSeparatorWidth = value;
        }
    }
    /// <summary>Optional per-column background fills for body rows. Null or missing entries use the row fill.</summary>
    public System.Collections.Generic.IReadOnlyList<global::OfficeIMO.OfficeColor?>? BodyColumnFills {
        get => _bodyColumnFills;
        set => _bodyColumnFills = value == null ? null : new System.Collections.Generic.List<global::OfficeIMO.OfficeColor?>(value);
    }
    /// <summary>Optional absolute per-cell background fills keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), global::OfficeIMO.OfficeColor>? CellFills {
        get => _cellFills;
        set {
            if (value != null) {
                foreach (var cellFill in value) {
                    if (cellFill.Key.Row < 0 || cellFill.Key.Column < 0) {
                        throw new System.ArgumentException("Table cell fill coordinates cannot be negative.", nameof(CellFills));
                    }
                }
            }

            _cellFills = value == null ? null : CopyCells(value);
        }
    }
    /// <summary>Optional proportional bars drawn inside cells, behind cell text, keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), PdfCellDataBar>? CellDataBars {
        get => _cellDataBars;
        set {
            if (value == null) {
                _cellDataBars = null;
                return;
            }

            var dataBars = new System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellDataBar>(value.Count);
            foreach (var cellDataBar in value) {
                if (cellDataBar.Key.Row < 0 || cellDataBar.Key.Column < 0) {
                    throw new System.ArgumentException("Table cell data bar coordinates cannot be negative.", nameof(CellDataBars));
                }

                if (cellDataBar.Value == null) {
                    throw new System.ArgumentException("Table cell data bars cannot contain null values.", nameof(CellDataBars));
                }

                dataBars[cellDataBar.Key] = cellDataBar.Value.Clone();
            }

            _cellDataBars = dataBars;
        }
    }
    /// <summary>Optional small vector icons drawn inside cells before cell text, keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), PdfCellIcon>? CellIcons {
        get => _cellIcons;
        set {
            if (value == null) {
                _cellIcons = null;
                return;
            }

            var icons = new System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellIcon>(value.Count);
            foreach (var cellIcon in value) {
                if (cellIcon.Key.Row < 0 || cellIcon.Key.Column < 0) {
                    throw new System.ArgumentException("Table cell icon coordinates cannot be negative.", nameof(CellIcons));
                }

                if (cellIcon.Value == null) {
                    throw new System.ArgumentException("Table cell icons cannot contain null values.", nameof(CellIcons));
                }

                icons[cellIcon.Key] = cellIcon.Value.Clone();
            }

            _cellIcons = icons;
        }
    }
    /// <summary>Optional side-specific per-cell border overrides keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), PdfCellBorder>? CellBorders {
        get => _cellBorders;
        set {
            if (value == null) {
                _cellBorders = null;
                return;
            }

            var borders = new System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellBorder>(value.Count);
            foreach (var cellBorder in value) {
                if (cellBorder.Key.Row < 0 || cellBorder.Key.Column < 0) {
                    throw new System.ArgumentException("Table cell border coordinates cannot be negative.", nameof(CellBorders));
                }

                ValidateCellBorder(cellBorder.Value, nameof(CellBorders));
                borders[cellBorder.Key] = cellBorder.Value.Clone();
            }

            _cellBorders = borders;
        }
    }
    /// <summary>Optional per-cell padding overrides keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), PdfCellPadding>? CellPaddings {
        get => _cellPaddings;
        set {
            if (value == null) {
                _cellPaddings = null;
                return;
            }

            var paddings = new System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellPadding>(value.Count);
            foreach (var cellPadding in value) {
                if (cellPadding.Key.Row < 0 || cellPadding.Key.Column < 0) {
                    throw new System.ArgumentException("Table cell padding coordinates cannot be negative.", nameof(CellPaddings));
                }

                ValidateCellPadding(cellPadding.Value, nameof(CellPaddings));
                paddings[cellPadding.Key] = cellPadding.Value.Clone();
            }

            _cellPaddings = paddings;
        }
    }
    /// <summary>Optional per-cell horizontal alignment overrides keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), OfficeAlignment>? CellAlignments {
        get => _cellAlignments;
        set {
            if (value == null) {
                _cellAlignments = _logicalCellAlignments = null;
                return;
            }

            System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>? logical = null;
            var resolved = new System.Collections.Generic.Dictionary<(int Row, int Column), OfficeAlignment>(value.Count);
            foreach (var cellAlignment in value) {
                if (cellAlignment.Key.Row < 0 || cellAlignment.Key.Column < 0) {
                    throw new System.ArgumentException("Table cell alignment coordinates cannot be negative.", nameof(CellAlignments));
                }

                StoreCellAlignment(ref logical, resolved, cellAlignment.Key, cellAlignment.Value, nameof(CellAlignments));
            }

            _logicalCellAlignments = logical;
            _cellAlignments = resolved;
        }
    }
    /// <summary>Optional per-cell vertical alignment overrides keyed by zero-based row and column.</summary>
    public System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), OfficeTextVerticalAlignment>? CellVerticalAlignments {
        get => _cellVerticalAlignments;
        set {
            if (value == null) {
                _cellVerticalAlignments = null;
                return;
            }

            var alignments = new System.Collections.Generic.Dictionary<(int Row, int Column), OfficeTextVerticalAlignment>(value.Count);
            foreach (var cellAlignment in value) {
                if (cellAlignment.Key.Row < 0 || cellAlignment.Key.Column < 0) {
                    throw new System.ArgumentException("Table cell vertical alignment coordinates cannot be negative.", nameof(CellVerticalAlignments));
                }

                Guard.TableCellVerticalAlign(cellAlignment.Value, nameof(CellVerticalAlignments));
                alignments[cellAlignment.Key] = cellAlignment.Value;
            }

            _cellVerticalAlignments = alignments;
        }
    }
    /// <summary>Text color for body rows. When null the writer’s default text color is used.</summary>
    public global::OfficeIMO.OfficeColor? TextColor { get; set; }
    /// <summary>Font size for body cells, as a physical length. When null the document default font size is used.</summary>
    public global::OfficeIMO.OfficeLength? FontSize {
        get => _fontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(FontSize), "Table body font size must be a positive finite value.");
            _fontSize = value;
        }
    }
    /// <summary>Line advance multiplier for wrapped cell text. When null the writer uses the default table line height.</summary>
    public double? LineHeight {
        get => _lineHeight;
        set {
            ValidateOptionalPositiveFiniteValue(value, nameof(LineHeight), "Table line height must be a positive finite value.");
            _lineHeight = value;
        }
    }
    /// <summary>Text color for header cells. When null the writer’s default text color is used.</summary>
    public global::OfficeIMO.OfficeColor? HeaderTextColor { get; set; }
    /// <summary>Font size for header cells, as a physical length. When null the body table font size is used.</summary>
    public global::OfficeIMO.OfficeLength? HeaderFontSize {
        get => _headerFontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(HeaderFontSize), "Table header font size must be a positive finite value.");
            _headerFontSize = value;
        }
    }
    /// <summary>When true, header cells use the bold variant of the document font family.</summary>
    public bool HeaderBold { get; set; } = true;
    /// <summary>Number of leading rows to render as table headers. Defaults to 1.</summary>
    public int HeaderRowCount {
        get => _headerRowCount;
        set {
            ValidateNonNegativeValue(value, nameof(HeaderRowCount), "Table header row count cannot be negative.");
            _headerRowCount = value;
        }
    }
    /// <summary>Number of leading header rows to repeat on following pages. When null, all configured header rows repeat.</summary>
    public int? RepeatHeaderRowCount {
        get => _repeatHeaderRowCount;
        set {
            if (value.HasValue) {
                ValidateNonNegativeValue(value.Value, nameof(RepeatHeaderRowCount), "Table repeating header row count cannot be negative.");
            }
            _repeatHeaderRowCount = value;
        }
    }
    /// <summary>
    /// Word 2010 and earlier layout: keeps repeated header rows with whole body rows only, without the
    /// first-fragment group. Set by document converters that reproduce those compatibility modes.
    /// </summary>
    internal bool KeepsRepeatedHeaderWithWholeRowsOnly { get; set; }
    /// <summary>Word gives the part of a row that continues on the next page the row's minimum height again.</summary>
    internal bool ContinuedRowsKeepMinimumHeight { get; set; }
    /// <summary>
    /// Minimum number of body rows kept with leading header rows when a table starts on a partially occupied page and the group fits on one page.
    /// Repeated header rows always stay with at least the first fragment of the following body row, so a long row
    /// splits instead of leaving the header alone at the bottom of a page. Set to zero to keep only that fragment
    /// with the header. Defaults to two.
    /// </summary>
    public int MinimumBodyRowsOnFirstPage {
        get => _minimumBodyRowsOnFirstPage;
        set {
            ValidateNonNegativeValue(value, nameof(MinimumBodyRowsOnFirstPage), "Table minimum first-page body row count cannot be negative.");
            _minimumBodyRowsOnFirstPage = value;
        }
    }
    /// <summary>Number of trailing rows to render as table footers. Defaults to 0.</summary>
    public int FooterRowCount {
        get => _footerRowCount;
        set {
            ValidateNonNegativeValue(value, nameof(FooterRowCount), "Table footer row count cannot be negative.");
            _footerRowCount = value;
        }
    }
    /// <summary>
    /// Minimum number of body rows kept with trailing footer rows on the table's final page when the group fits on one page.
    /// Set to zero to disable this pagination constraint. Defaults to two.
    /// </summary>
    public int MinimumBodyRowsOnLastPage {
        get => _minimumBodyRowsOnLastPage;
        set {
            ValidateNonNegativeValue(value, nameof(MinimumBodyRowsOnLastPage), "Table minimum final-page body row count cannot be negative.");
            _minimumBodyRowsOnLastPage = value;
        }
    }
    /// <summary>Text color for footer cells. When null the writer’s default text color is used.</summary>
    public global::OfficeIMO.OfficeColor? FooterTextColor { get; set; }
    /// <summary>Font size for footer cells, as a physical length. When null the body table font size is used.</summary>
    public global::OfficeIMO.OfficeLength? FooterFontSize {
        get => _footerFontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(FooterFontSize), "Table footer font size must be a positive finite value.");
            _footerFontSize = value;
        }
    }
    /// <summary>When true, footer cells use the bold variant of the document font family.</summary>
    public bool FooterBold { get; set; } = true;
    /// <summary>Left padding inside each cell, as a physical length. When null, 4 points are used.</summary>
    public global::OfficeIMO.OfficeLength? CellPaddingLeft {
        get => _cellPaddingLeft;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(CellPaddingLeft), "Table left cell padding must be a non-negative finite value.");
            _cellPaddingLeft = value;
        }
    }
    /// <summary>Right padding inside each cell, as a physical length. When null, 4 points are used.</summary>
    public global::OfficeIMO.OfficeLength? CellPaddingRight {
        get => _cellPaddingRight;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(CellPaddingRight), "Table right cell padding must be a non-negative finite value.");
            _cellPaddingRight = value;
        }
    }
    /// <summary>Top padding inside each cell, as a physical length. When null, 2 points are used.</summary>
    public global::OfficeIMO.OfficeLength? CellPaddingTop {
        get => _cellPaddingTop;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(CellPaddingTop), "Table top cell padding must be a non-negative finite value.");
            _cellPaddingTop = value;
        }
    }
    /// <summary>Bottom padding inside each cell, as a physical length. When null, 2 points are used.</summary>
    public global::OfficeIMO.OfficeLength? CellPaddingBottom {
        get => _cellPaddingBottom;
        set {
            ValidateOptionalNonNegativeFiniteValue(value?.ToPoints(), nameof(CellPaddingBottom), "Table bottom cell padding must be a non-negative finite value.");
            _cellPaddingBottom = value;
        }
    }
    internal double EffectiveCellPaddingLeft => CellPaddingLeft?.ToPoints() ?? 4D;
    internal double EffectiveCellPaddingRight => CellPaddingRight?.ToPoints() ?? 4D;
    internal double EffectiveCellPaddingTop => CellPaddingTop?.ToPoints() ?? 2D;
    internal double EffectiveCellPaddingBottom => CellPaddingBottom?.ToPoints() ?? 2D;
    /// <summary>Optional spacing between adjacent table cells, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength CellSpacing {
        get => _cellSpacing;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(CellSpacing), "Table cell spacing must be a non-negative finite value.");
            _cellSpacing = value;
        }
    }
    /// <summary>Optional minimum row height as a physical length. Set to 0 to size rows from wrapped content.</summary>
    public global::OfficeIMO.OfficeLength MinRowHeight {
        get => _minRowHeight;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(MinRowHeight), "Table minimum row height must be a non-negative finite value.");
            _minRowHeight = value;
        }
    }
    /// <summary>Optional per-row minimum heights as a physical length. Null entries fall back to <see cref="MinRowHeight"/>.</summary>
    public System.Collections.Generic.IReadOnlyList<global::OfficeIMO.OfficeLength?>? RowMinHeights {
        get => _rowMinHeights;
        set {
            if (value == null) {
                _rowMinHeights = null;
                return;
            }

            var heights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(value.Count);
            foreach (global::OfficeIMO.OfficeLength? height in value) {
                ValidateOptionalNonNegativeFiniteValue(height?.ToPoints(), nameof(RowMinHeights), "Table row minimum heights must be non-negative finite values.");
                heights.Add(height);
            }

            _rowMinHeights = heights;
        }
    }
    /// <summary>Optional per-row fixed heights as a physical length. Null entries use content-driven row sizing and minimum row heights.</summary>
    public System.Collections.Generic.IReadOnlyList<global::OfficeIMO.OfficeLength?>? FixedRowHeights {
        get => _fixedRowHeights;
        set {
            if (value == null) {
                _fixedRowHeights = null;
                return;
            }

            var heights = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(value.Count);
            foreach (global::OfficeIMO.OfficeLength? height in value) {
                ValidateOptionalNonNegativeFiniteValue(height?.ToPoints(), nameof(FixedRowHeights), "Table fixed row heights must be non-negative finite values.");
                heights.Add(height);
            }

            _fixedRowHeights = heights;
        }
    }
    /// <summary>Vertical space before the table, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength SpacingBefore {
        get => _spacingBefore;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingBefore), "Table spacing before must be a non-negative finite value.");
            _spacingBefore = value;
        }
    }
    /// <summary>Vertical space to reserve before table content when the same table continues on a new page.</summary>
    public global::OfficeIMO.OfficeLength PageContinuationSpacingBefore {
        get => _pageContinuationSpacingBefore;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(PageContinuationSpacingBefore), "Table page continuation spacing before must be a non-negative finite value.");
            _pageContinuationSpacingBefore = value;
        }
    }
    /// <summary>Optional text rendered above the table grid as part of the table flow.</summary>
    public string? Caption { get; set; }
    /// <summary>Optional alternate text attached to the tagged PDF table structure. This is not rendered visibly.</summary>
    public string? AltText { get; set; }
    /// <summary>Caption alignment inside the rendered table width.</summary>
    public OfficeAlignment CaptionAlignment {
        get => Guard.LeftCenterRightAlign(_captionAlign, nameof(CaptionAlignment), "Table caption");
        set {
            Guard.LeftCenterRightAlign(value, nameof(CaptionAlignment), "Table caption");
            _captionAlign = value;
        }
    }
    /// <summary>Caption text color. When null the writer's default text color is used.</summary>
    public global::OfficeIMO.OfficeColor? CaptionColor { get; set; }
    /// <summary>Caption font size as a physical length. When null the document default font size is used.</summary>
    public global::OfficeIMO.OfficeLength? CaptionFontSize {
        get => _captionFontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(CaptionFontSize), "Table caption font size must be a positive finite value.");
            _captionFontSize = value;
        }
    }
    /// <summary>Vertical space between the caption and table grid, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength CaptionSpacingAfter {
        get => _captionSpacingAfter;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(CaptionSpacingAfter), "Table caption spacing after must be a non-negative finite value.");
            _captionSpacingAfter = value;
        }
    }
    /// <summary>Vertical space after the table, as a physical length.</summary>
    public global::OfficeIMO.OfficeLength SpacingAfter {
        get => _spacingAfter;
        set {
            ValidateNonNegativeFiniteValue(value.ToPoints(), nameof(SpacingAfter), "Table spacing after must be a non-negative finite value.");
            _spacingAfter = value;
        }
    }
    /// <summary>Baseline adjustment as a physical length to fine-tune text vertical placement.</summary>
    public global::OfficeIMO.OfficeLength RowBaselineOffset {
        get => _rowBaselineOffset;
        set {
            ValidateFiniteValue(value.ToPoints(), nameof(RowBaselineOffset), "Table row baseline offset must be a finite value.");
            _rowBaselineOffset = value;
        }
    }
    /// <summary>Optional maximum rendered table width, as a physical length. When null the table uses the available frame width.</summary>
    public global::OfficeIMO.OfficeLength? MaxWidth {
        get => _maxWidth;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(MaxWidth), "Table max width must be a positive finite value.");
            _maxWidth = value;
        }
    }
    /// <summary>
    /// Optional preferred rendered table width, as a physical length. Auto-fit tables may expand beyond this width
    /// to satisfy measured content, up to <see cref="MaxWidth"/> or the available frame width.
    /// </summary>
    public global::OfficeIMO.OfficeLength? PreferredWidth {
        get => _preferredWidth;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(PreferredWidth), "Table preferred width must be a positive finite value.");
            _preferredWidth = value;
        }
    }
    /// <summary>When true, the resolved table frame width is preserved even if measured columns would otherwise shrink to their content.</summary>
    public bool PreserveWidth { get; set; }
    /// <summary>When true, table rows can reduce their font size to keep cell text within the resolved cell width.</summary>
    public bool ShrinkTextToFit { get; set; }
    /// <summary>Smallest font size, as a physical length, used by row or cell text shrinking. When null the writer uses 6 points.</summary>
    public global::OfficeIMO.OfficeLength? MinimumShrinkFontSize {
        get => _minimumShrinkFontSize;
        set {
            ValidateOptionalPositiveFiniteValue(value?.ToPoints(), nameof(MinimumShrinkFontSize), "Table minimum shrink font size must be a positive finite value.");
            _minimumShrinkFontSize = value;
        }
    }
    /// <summary>Optional per-column alignment; defaults to Left.</summary>
    public System.Collections.Generic.IReadOnlyList<OfficeAlignment>? Alignments {
        get => _alignments;
        set {
            var logical = value == null ? null : new System.Collections.Generic.List<OfficeAlignment>(value);
            _alignments = logical?.ConvertAll(alignment => Guard.TableColumnAlign(alignment, nameof(Alignments)));
            _logicalAlignments = logical;
        }
    }
    /// <summary>Optional per-column vertical alignment; defaults to Top.</summary>
    public System.Collections.Generic.IReadOnlyList<OfficeTextVerticalAlignment>? VerticalAlignments {
        get => _verticalAlignments;
        set {
            if (value != null) {
                foreach (var alignment in value) {
                    Guard.TableCellVerticalAlign(alignment, nameof(VerticalAlignments));
                }
            }

            _verticalAlignments = value == null ? null : new System.Collections.Generic.List<OfficeTextVerticalAlignment>(value);
        }
    }
    /// <summary>Optional fixed column widths as a physical length. Null or missing entries are sized by relative weights.</summary>
    public System.Collections.Generic.IReadOnlyList<global::OfficeIMO.OfficeLength?>? ColumnWidths {
        get => _columnWidths;
        set {
            ValidateOptionalPositiveFiniteValues(value, nameof(ColumnWidths), "Table fixed column widths must be positive finite values.");
            _columnWidths = value == null ? null : new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(value);
        }
    }
    /// <summary>Optional minimum column widths as a physical length. Null or missing entries have no explicit minimum.</summary>
    public System.Collections.Generic.IReadOnlyList<global::OfficeIMO.OfficeLength?>? ColumnMinWidths {
        get => _columnMinWidths;
        set {
            ValidateOptionalPositiveFiniteValues(value, nameof(ColumnMinWidths), "Table minimum column widths must be positive finite values.");
            _columnMinWidths = value == null ? null : new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(value);
        }
    }
    /// <summary>Optional maximum column widths as a physical length. Null or missing entries have no explicit maximum.</summary>
    public System.Collections.Generic.IReadOnlyList<global::OfficeIMO.OfficeLength?>? ColumnMaxWidths {
        get => _columnMaxWidths;
        set {
            ValidateOptionalPositiveFiniteValues(value, nameof(ColumnMaxWidths), "Table maximum column widths must be positive finite values.");
            _columnMaxWidths = value == null ? null : new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(value);
        }
    }
    /// <summary>Optional relative column width weights. Missing columns default to 1.0.</summary>
    public System.Collections.Generic.IReadOnlyList<double>? ColumnWidthWeights {
        get => _columnWidthWeights;
        set {
            ValidatePositiveFiniteValues(value, nameof(ColumnWidthWeights), "Table column width weights must be positive finite values.");
            _columnWidthWeights = value == null ? null : new System.Collections.Generic.List<double>(value);
        }
    }
    /// <summary>When true, flexible column widths are weighted from measured table content using OfficeIMO.Drawing.</summary>
    public bool AutoFitColumns { get; set; }
    /// <summary>When true, cell values that look numeric are right-aligned automatically.</summary>
    public bool RightAlignNumeric { get; set; }
    /// <summary>When true, the table moves as a unit instead of splitting across pages when it fits in the page frame.</summary>
    public bool KeepTogether { get; set; }
    /// <summary>
    /// When true, the table moves with the first visible part of the following block when they fit together.
    /// A positioned table placed at the flow position moves to the next page when the following block cannot start beside it.
    /// </summary>
    public bool KeepWithNext { get; set; }
    /// <summary>When true, a single row that is taller than the page frame may split across pages by wrapped text line.</summary>
    public bool AllowRowBreakAcrossPages { get; set; } = true;
    /// <summary>Optional per-row row-break overrides. Null entries fall back to <see cref="AllowRowBreakAcrossPages"/>.</summary>
    public System.Collections.Generic.IReadOnlyList<bool?>? RowAllowBreakAcrossPages {
        get => _rowAllowBreakAcrossPages;
        set => _rowAllowBreakAcrossPages = value == null ? null : new System.Collections.Generic.List<bool?>(value);
    }
    /// <summary>
    /// Optional per-row page breaks. A row whose entry is true starts on a new page, unless nothing is above it on its
    /// page yet; a break before the first row moves the whole table. In columns the row starts a new page, not the next
    /// column. A break after the first row splits the table, so <see cref="KeepTogether"/>, <see cref="KeepWithNext"/>
    /// and the first- and last-page row minimums do not reach past it. Missing entries mean no break. Headers and
    /// footers have no pages to break, so their tables ignore it.
    /// </summary>
    public System.Collections.Generic.IReadOnlyList<bool>? RowPageBreakBefore {
        get => _rowPageBreakBefore;
        set => _rowPageBreakBefore = value == null ? null : new System.Collections.Generic.List<bool>(value);
    }

    /// <summary>
    /// Names the source cell of a table cell, by row and column index, for summarized clipping diagnostics.
    /// Null, or a null result, keeps the cell's findings as individual diagnostics.
    /// </summary>
    internal System.Func<int, int, PdfTableCellDiagnosticAddress?>? DiagnosticCellAddress { get; set; }

    /// <summary>
    /// Shadow behind the table rows, or null for none. It never shows through the table, and the edges where a page or column break cuts the table cast none.
    /// Offsets, blur and spread are in points; positive offsets move the shadow right and down, and a negative spread makes it smaller
    /// than the table. It takes no room in the layout and moves no page break.
    /// </summary>
    public OfficeIMO.Drawing.OfficeShadow? Shadow { get; set; }

    /// <summary>This prepared style for a page that the row opens. It shares everything else, so a long table costs no copy per page.</summary>
    internal PdfTableStyle WithBreakRow(int? row) {
        if (BreakRow == row) return this;
        var style = (PdfTableStyle)MemberwiseClone();
        style.BreakRow = row;
        return style;
    }

    /// <summary>Creates a deep copy of this style.</summary>
    public PdfTableStyle Clone() {
        var clone = new PdfTableStyle {
            DiagnosticCellAddress = DiagnosticCellAddress,
            IsRightToLeft = IsRightToLeft,
            BorderColor = BorderColor,
            ConsumesVerticalFlow = ConsumesVerticalFlow,
            ClipTextToCellBounds = ClipTextToCellBounds,
            PreservePartialCellLines = PreservePartialCellLines,
            PreservePartialFixedRowLines = PreservePartialFixedRowLines,
            GrowLastSpannedRow = GrowLastSpannedRow,
            FitRowsToPage = FitRowsToPage,
            CenterOuterBorderPairs = CenterOuterBorderPairs,
            RowOverflowHeights = RowOverflowHeights,
            FramePadding = FramePadding,
            RowKeepWithNext = RowKeepWithNext,
            DropPaddingInNarrowColumns = DropPaddingInNarrowColumns, CellsNarrowerThanBorders = CellsNarrowerThanBorders,
            Position = Position,
            BorderWidth = BorderWidth,
            CornerRadius = CornerRadius,
            Shadow = Shadow,
            HeaderFill = HeaderFill,
            FooterFill = FooterFill,
            BandedRowFill = BandedRowFill,
            RowSeparatorColor = RowSeparatorColor,
            RowSeparatorWidth = RowSeparatorWidth,
            HeaderSeparatorColor = HeaderSeparatorColor,
            HeaderSeparatorWidth = HeaderSeparatorWidth,
            FooterSeparatorColor = FooterSeparatorColor,
            FooterSeparatorWidth = FooterSeparatorWidth,
            TextColor = TextColor,
            FontSize = FontSize,
            LineHeight = LineHeight,
            HeaderTextColor = HeaderTextColor,
            HeaderFontSize = HeaderFontSize,
            HeaderBold = HeaderBold,
            HeaderRowCount = HeaderRowCount,
            RepeatHeaderRowCount = RepeatHeaderRowCount,
            KeepsRepeatedHeaderWithWholeRowsOnly = KeepsRepeatedHeaderWithWholeRowsOnly,
            ContinuedRowsKeepMinimumHeight = ContinuedRowsKeepMinimumHeight,
            MinimumBodyRowsOnFirstPage = MinimumBodyRowsOnFirstPage,
            FooterRowCount = FooterRowCount,
            MinimumBodyRowsOnLastPage = MinimumBodyRowsOnLastPage,
            FooterTextColor = FooterTextColor,
            FooterFontSize = FooterFontSize,
            FooterBold = FooterBold,
            CellPaddingLeft = CellPaddingLeft,
            CellPaddingRight = CellPaddingRight,
            CellPaddingTop = CellPaddingTop,
            CellPaddingBottom = CellPaddingBottom,
            CellPaddingFromBorderInterior = CellPaddingFromBorderInterior,
            UsesWord2013TableLayout = UsesWord2013TableLayout,
            CollapseHorizontalCellBorders = CollapseHorizontalCellBorders,
            BreakBorders = BreakBorders,
            BreakRow = BreakRow,
            CellTextClipIncludesVerticalPadding = CellTextClipIncludesVerticalPadding,
            CompressFixedColumnsAboveMinimums = CompressFixedColumnsAboveMinimums,
            BorderFrame = BorderFrame?.Clone(),
            CellSpacing = CellSpacing,
            CentersCompleteLineBoxes = CentersCompleteLineBoxes,
            CellLinePlacements = CellLinePlacements,
            MinRowHeight = MinRowHeight,
            RowMinHeights = RowMinHeights,
            FixedRowHeights = FixedRowHeights,
            SpacingBefore = SpacingBefore,
            PageContinuationSpacingBefore = PageContinuationSpacingBefore,
            Caption = Caption,
            AltText = AltText,
            CaptionAlignment = _captionAlign,
            CaptionColor = CaptionColor,
            CaptionFontSize = CaptionFontSize,
            CaptionSpacingAfter = CaptionSpacingAfter,
            SpacingAfter = SpacingAfter,
            RowBaselineOffset = RowBaselineOffset,
            PreferredWidth = PreferredWidth,
            MaxWidth = MaxWidth,
            PreferredWidthFraction = PreferredWidthFraction,
            MaxWidthFraction = MaxWidthFraction,
            FrameWidthAdjustment = FrameWidthAdjustment,
            ResolvedWidthAdjustment = ResolvedWidthAdjustment,
            PreserveWidth = PreserveWidth,
            AllowWidthBeyondFrame = AllowWidthBeyondFrame,
            ShrinkTextToFit = ShrinkTextToFit,
            MinimumShrinkFontSize = MinimumShrinkFontSize,
            IndentStart = IndentStart,
            HorizontalOffset = HorizontalOffset,
            AutoFitColumns = AutoFitColumns,
            AutoFitWidthUsesContentMinimum = AutoFitWidthUsesContentMinimum,
            PreserveAuthoredPreferencesAtWidthLimit = PreserveAuthoredPreferencesAtWidthLimit,
            AutoFitUnspecifiedWidthToContent = AutoFitUnspecifiedWidthToContent,
            RightAlignNumeric = RightAlignNumeric,
            KeepTogether = KeepTogether,
            KeepWithNext = KeepWithNext,
            AllowRowBreakAcrossPages = AllowRowBreakAcrossPages,
            RowAllowBreakAcrossPages = RowAllowBreakAcrossPages,
            RowPageBreakBefore = RowPageBreakBefore
        };
        clone.BodyColumnFills = BodyColumnFills;
        if (AutoFitCellPreferredWidthPoints != null)
            clone.AutoFitCellPreferredWidthPoints = new System.Collections.Generic.Dictionary<(int Row, int Column), double>(AutoFitCellPreferredWidthPoints);
        clone.CellFills = CellFills;
        clone.CellDataBars = CellDataBars;
        clone.CellIcons = CellIcons;
        clone.CellBorders = CellBorders;
        clone.CellPaddings = CellPaddings;
        clone.CellHeaderScopes = CellHeaderScopes;
        clone.CellAlignments = LogicalCellAlignments;
        clone.CellVerticalAlignments = CellVerticalAlignments;
        clone.Alignments = _logicalAlignments;
        clone.VerticalAlignments = VerticalAlignments;
        if (ColumnWidths != null) clone.ColumnWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(ColumnWidths);
        if (ColumnMinWidths != null) clone.ColumnMinWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(ColumnMinWidths);
        clone.AutoFitPreferencesShareTableWidth = AutoFitPreferencesShareTableWidth;
        if (AutoFitColumnPreferredWidthPoints != null) clone.AutoFitColumnPreferredWidthPoints = new System.Collections.Generic.List<double?>(AutoFitColumnPreferredWidthPoints);
        if (ImportedColumnWidthFractions != null) clone.ImportedColumnWidthFractions = new System.Collections.Generic.List<double?>(ImportedColumnWidthFractions);
        clone.AutomaticColumnFit = AutomaticColumnFit;
        clone.StoredColumnWidthsAreFinal = StoredColumnWidthsAreFinal;
        if (StoredColumnWidths != null) clone.StoredColumnWidths = new System.Collections.Generic.List<double>(StoredColumnWidths);
        if (ColumnMaxWidths != null) clone.ColumnMaxWidths = new System.Collections.Generic.List<global::OfficeIMO.OfficeLength?>(ColumnMaxWidths);
        if (ColumnWidthWeights != null) clone.ColumnWidthWeights = new System.Collections.Generic.List<double>(ColumnWidthWeights);
        clone.RepeatFooterRows = RepeatFooterRows;
        clone.PageSummary = PageSummary?.Clone();
        return clone;
    }

    /// <summary>Per-cell padding overrides that the layout engine adjusts in place on a prepared copy of a style.</summary>
    internal System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellPadding> EditableCellPaddings => _cellPaddings ??= new();

    private static System.Collections.Generic.Dictionary<(int Row, int Column), TValue> CopyCells<TValue>(System.Collections.Generic.IReadOnlyDictionary<(int Row, int Column), TValue> values) {
        var copy = new System.Collections.Generic.Dictionary<(int Row, int Column), TValue>(values.Count);
        foreach (var item in values) copy[item.Key] = item.Value;
        return copy;
    }

    private static void ValidateOptionalPositiveFiniteValues(System.Collections.Generic.IEnumerable<global::OfficeIMO.OfficeLength?>? values, string paramName, string message) {
        if (values == null) {
            return;
        }

        foreach (var value in values) {
            if (value.HasValue && (value.Value.ToPoints() <= 0 || double.IsNaN(value.Value.ToPoints()) || double.IsInfinity(value.Value.ToPoints()))) {
                throw new System.ArgumentException(message, paramName);
            }
        }
    }

    private static void ValidatePositiveFiniteValues(System.Collections.Generic.IEnumerable<double>? values, string paramName, string message) {
        if (values == null) {
            return;
        }

        foreach (double value in values) {
            if (value <= 0 || double.IsNaN(value) || double.IsInfinity(value)) {
                throw new System.ArgumentException(message, paramName);
            }
        }
    }

    private static void ValidateNonNegativeValue(int value, string paramName, string message) {
        if (value < 0) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidateNonNegativeFiniteValue(double value, string paramName, string message) {
        if (value < 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidatePositiveFiniteValue(double value, string paramName, string message) {
        if (value <= 0 || double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidateOptionalNonNegativeFiniteValue(double? value, string paramName, string message) {
        if (value.HasValue) {
            ValidateNonNegativeFiniteValue(value.Value, paramName, message);
        }
    }

    private static void ValidateOptionalPositiveFiniteValue(double? value, string paramName, string message) {
        if (value.HasValue) {
            ValidatePositiveFiniteValue(value.Value, paramName, message);
        }
    }

    private static void ValidateFiniteValue(double value, string paramName, string message) {
        if (double.IsNaN(value) || double.IsInfinity(value)) {
            throw new System.ArgumentException(message, paramName);
        }
    }

    private static void ValidateCellBorder(PdfCellBorder? border, string paramName) {
        if (border == null || border.Width.ToPoints() < 0 || double.IsNaN(border.Width.ToPoints()) || double.IsInfinity(border.Width.ToPoints())) {
            throw new System.ArgumentException("Table cell border widths must be non-negative finite values.", paramName);
        }
    }

    private static void ValidateCellPadding(PdfCellPadding? padding, string paramName) {
        if (padding == null) {
            throw new System.ArgumentException("Table cell padding values cannot be null.", paramName);
        }
    }
}
