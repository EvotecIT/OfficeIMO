using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.IWork;

/// <summary>One materialized value or empty cell with selected styles or unsupported features shared by Pages, Numbers, and Keynote table projections.</summary>
public sealed partial class IWorkTableCell {
    internal IWorkTableCell(int row, int column, IWorkCellKind kind, object? value,
        string? formula = null, string? error = null, IWorkCellKind? valueKind = null,
        bool formulaIsComplete = false, IWorkTextContent? richText = null,
        bool cachedValueIsComplete = true, bool sourceFormulaIsDeclared = false,
        bool hasDecodeError = false, IWorkNumberFormat? numberFormat = null,
        string? sourceNumberText = null, bool numericValueIsApproximate = false, Internal.IWorkFormulaDefinition? formulaDefinition = null, IWorkCellFill? fill = null,
        IWorkCellPadding? padding = null, OfficeTextVerticalAlignment? verticalAlignment = null, IWorkParagraphStyle? paragraphStyle = null, bool hasSelectedTextStyle = false, bool hasUnresolvedFill = false, IWorkCellUnsupportedFeatures unsupportedFeatures = IWorkCellUnsupportedFeatures.None, IWorkCellComment? comment = null, Internal.IWorkCellBorderStyle? borderStyle = null, bool hasUnresolvedPadding = false, bool hasUnresolvedVerticalAlignment = false) {
        Row = row;
        Column = column;
        Kind = kind;
        ValueKind = valueKind ?? kind;
        Value = value;
        Formula = formula;
        FormulaIsComplete = formulaIsComplete;
        SourceFormulaIsDeclared = sourceFormulaIsDeclared || kind == IWorkCellKind.Formula;
        CachedValueIsComplete = cachedValueIsComplete;
        Error = error;
        HasDecodeError = hasDecodeError;
        RichText = richText;
        NumberFormat = numberFormat;
        SourceNumberText = sourceNumberText;
        NumericValueIsApproximate = numericValueIsApproximate;
        FormulaDefinition = formulaDefinition;
        Fill = fill;
        Padding = padding;
        VerticalAlignment = verticalAlignment;
        ParagraphStyle = paragraphStyle;
        HasSelectedTextStyle = hasSelectedTextStyle;
        HasUnresolvedFill = hasUnresolvedFill;
        UnsupportedFeatures = unsupportedFeatures;
        Comment = comment;
        BorderStyle = borderStyle;
        HasUnresolvedPadding = hasUnresolvedPadding;
        HasUnresolvedVerticalAlignment = hasUnresolvedVerticalAlignment;
    }

    /// <summary>Gets the one-based row position.</summary>
    public int Row { get; }
    /// <summary>Gets the one-based column position.</summary>
    public int Column { get; }
    /// <summary>Gets the recovered value kind.</summary>
    public IWorkCellKind Kind { get; }
    /// <summary>Gets the type of <see cref="Value"/>, including the cached-value type of a formula cell.</summary>
    public IWorkCellKind ValueKind { get; }
    /// <summary>Gets the typed cached value, when one was recovered.</summary>
    public object? Value { get; }
    /// <summary>Gets the reconstructed source formula, including its leading equals sign, or a visible marker when incomplete.</summary>
    /// <remarks>Bound Numbers table references use quoted source sheet and table labels.
    /// Destination adapters render those references using their actual destination names.</remarks>
    public string? Formula { get; }
    /// <summary>Gets whether <see cref="Formula"/> is a complete reconstructed source expression.</summary>
    public bool FormulaIsComplete { get; }
    /// <summary>Gets whether a supported source cell header declares a formula, even when its contents could not be decoded.</summary>
    public bool SourceFormulaIsDeclared { get; }
    /// <summary>Gets whether the recovered cached value is complete.</summary>
    public bool CachedValueIsComplete { get; }
    /// <summary>Gets an error marker or cell-level decode failure without failing the surrounding table.</summary>
    public string? Error { get; }
    /// <summary>Gets whether a storage or value decoding failure replaced this cell with an error. A recovered native error marker does not set this flag; false does not establish complete field fidelity.</summary>
    public bool HasDecodeError { get; }
    /// <summary>Gets source rich text for a text or formula cell, including runs, styles, and hyperlinks when recovered.</summary>
    public IWorkTextContent? RichText { get; }
    /// <summary>Gets the supported source numeric or duration format. Null means absent or unresolved; source diagnostics distinguish unsupported declarations. Raw display text does not apply this format.</summary>
    public IWorkNumberFormat? NumberFormat { get; }
    /// <summary>Gets the exact normalized source Decimal128 value in invariant coefficient/exponent notation when <see cref="NumericValueIsApproximate"/> is true. This includes decimal formula caches.</summary>
    public string? SourceNumberText { get; }
    /// <summary>Gets whether a source Decimal128 value exceeds the fifteen-significant-digit portable numeric contract. The recovered double remains available and conversion reports an approximation.</summary>
    public bool NumericValueIsApproximate { get; }

    /// <summary>Gets the supported selected native cell fill. Null means absent or unresolved;
    /// <see cref="IWorkCellFill.IsNone"/> distinguishes an explicit no-fill override.</summary>
    public IWorkCellFill? Fill { get; }

    /// <summary>Gets selected native padding. Null means absent or unresolved; an explicit empty message retains zero on all four sides.</summary>
    public IWorkCellPadding? Padding { get; }

    /// <summary>Gets selected native vertical alignment. Null means absent or unresolved.</summary>
    public OfficeTextVerticalAlignment? VerticalAlignment { get; }

    /// <summary>Gets supported selected cell-style borders. Null means no selected declaration;
    /// an absent side may also be unresolved. Table defaults and sparse edge edits are resolved by <see cref="IWorkTable.GetBorders"/>.</summary>
    public OfficeBorderBox? Borders => BorderStyle?.HasDeclarations == true ? BorderStyle.Borders : null;
    internal Internal.IWorkCellBorderStyle? BorderStyle { get; }

    /// <summary>Gets the supported explicitly selected paragraph style, or null when absent or unresolved. Table defaults are available through <see cref="IWorkTable.GetParagraphStyle"/>.</summary>
    public IWorkParagraphStyle? ParagraphStyle { get; }
    /// <summary>Gets readable selected conditional-style, applied-rule, comment and scalar-format fields whose contents remain unassessed. None does not establish complete fidelity; undecoded cells are covered by their decode issues.</summary>
    public IWorkCellUnsupportedFeatures UnsupportedFeatures { get; }
    internal bool HasSelectedTextStyle { get; }
    internal bool HasUnresolvedPadding { get; }
    internal bool HasUnresolvedVerticalAlignment { get; }
    internal bool HasUnresolvedFill { get; }
    /// <summary>Gets a qualified root cell comment. Replies and unresolved selectors remain in source diagnostics.</summary>
    public IWorkCellComment? Comment { get; }

    internal bool HasCellFormatting => NumberFormat != null || HasUnresolvedFill || HasUnresolvedPadding || HasUnresolvedVerticalAlignment
        || Fill != null || Padding != null || VerticalAlignment != null || HasSelectedTextStyle || BorderStyle?.HasDeclarations == true;

    internal Internal.IWorkFormulaDefinition? FormulaDefinition { get; }

    internal IWorkTableCell WithFormula(Internal.IWorkFormulaResult result) =>
        new(Row, Column, Kind, Value, result.Text.Length == 0 ? "=?" : result.Text, Error, ValueKind, result.IsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, NumberFormat,
            SourceNumberText, NumericValueIsApproximate, FormulaDefinition, Fill, Padding, VerticalAlignment, ParagraphStyle, HasSelectedTextStyle, HasUnresolvedFill, UnsupportedFeatures, Comment, BorderStyle, HasUnresolvedPadding, HasUnresolvedVerticalAlignment);

    internal IWorkTableCell WithNumberFormat(IWorkNumberFormat format) =>
        new(Row, Column, Kind, Value, Formula, Error, ValueKind, FormulaIsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, format,
            SourceNumberText, NumericValueIsApproximate, FormulaDefinition, Fill, Padding, VerticalAlignment, ParagraphStyle, HasSelectedTextStyle, HasUnresolvedFill, UnsupportedFeatures, Comment, BorderStyle, HasUnresolvedPadding, HasUnresolvedVerticalAlignment);

    internal IWorkTableCell WithSourceNumber(string text, bool approximate) =>
        new(Row, Column, Kind, Value, Formula, Error, ValueKind, FormulaIsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, NumberFormat,
            text, approximate, FormulaDefinition, Fill, Padding, VerticalAlignment, ParagraphStyle, HasSelectedTextStyle, HasUnresolvedFill, UnsupportedFeatures, Comment, BorderStyle, HasUnresolvedPadding, HasUnresolvedVerticalAlignment);
    internal IWorkTableCell WithStyle(Internal.IWorkTableCellStyle style) =>
        new(Row, Column, Kind, Value, Formula, Error, ValueKind, FormulaIsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, NumberFormat,
            SourceNumberText, NumericValueIsApproximate, FormulaDefinition, style.Fill, style.Padding, style.VerticalAlignment, ParagraphStyle, HasSelectedTextStyle, !style.FillIsComplete, UnsupportedFeatures, Comment, style.Borders, !style.PaddingIsComplete, !style.VerticalAlignmentIsComplete);

    internal IWorkTableCell WithParagraphStyle(IWorkParagraphStyle? style) =>
        new(Row, Column, Kind, Value, Formula, Error, ValueKind, FormulaIsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, NumberFormat,
            SourceNumberText, NumericValueIsApproximate, FormulaDefinition, Fill, Padding, VerticalAlignment, style, true, HasUnresolvedFill, UnsupportedFeatures, Comment, BorderStyle, HasUnresolvedPadding, HasUnresolvedVerticalAlignment);

    internal IWorkTableCell WithUnsupportedFeatures(IWorkCellUnsupportedFeatures features) =>
        new(Row, Column, Kind, Value, Formula, Error, ValueKind, FormulaIsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, NumberFormat,
            SourceNumberText, NumericValueIsApproximate, FormulaDefinition, Fill, Padding, VerticalAlignment, ParagraphStyle, HasSelectedTextStyle, HasUnresolvedFill, features, Comment, BorderStyle, HasUnresolvedPadding, HasUnresolvedVerticalAlignment);

    internal IWorkTableCell WithComment(IWorkCellComment comment) =>
        new(Row, Column, Kind, Value, Formula, Error, ValueKind, FormulaIsComplete,
            RichText, CachedValueIsComplete, SourceFormulaIsDeclared, HasDecodeError, NumberFormat,
            SourceNumberText, NumericValueIsApproximate, FormulaDefinition, Fill, Padding, VerticalAlignment,
            ParagraphStyle, HasSelectedTextStyle, HasUnresolvedFill, UnsupportedFeatures, comment, BorderStyle, HasUnresolvedPadding, HasUnresolvedVerticalAlignment);

    /// <summary>Gets a culture-invariant display representation of the recovered value or formula.</summary>
    public string DisplayText => Kind switch {
        IWorkCellKind.Boolean => Convert.ToBoolean(Value, CultureInfo.InvariantCulture) ? "TRUE" : "FALSE",
        IWorkCellKind.DateTime when Value is DateTime date => FormatDateTime(date),
        IWorkCellKind.Duration when Value is double seconds => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(seconds, CultureInfo.InvariantCulture) + "s",
        IWorkCellKind.Formula => Formula ?? "=?",
        IWorkCellKind.Error => Error ?? "#ERROR",
        _ => OfficeIMO.OfficeRoundTripNumberText.FormatObject(Value, CultureInfo.InvariantCulture) ?? string.Empty
    };

    /// <summary>Gets a culture-invariant display representation of the cached value, including for formula cells.</summary>
    public string CachedDisplayText => ValueKind switch {
        IWorkCellKind.Boolean => Convert.ToBoolean(Value, CultureInfo.InvariantCulture) ? "TRUE" : "FALSE",
        IWorkCellKind.DateTime when Value is DateTime date => FormatDateTime(date),
        IWorkCellKind.Duration when Value is double seconds => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(seconds, CultureInfo.InvariantCulture) + "s",
        IWorkCellKind.Error => Error ?? "#ERROR",
        _ => OfficeIMO.OfficeRoundTripNumberText.FormatObject(Value, CultureInfo.InvariantCulture) ?? string.Empty
    };

    private static string FormatDateTime(DateTime value) =>
        value.ToString("yyyy-MM-dd HH:mm:ss.FFFFFFF", CultureInfo.InvariantCulture);
}

/// <summary>One rectangular merged-cell range in an iWork table.</summary>
public sealed class IWorkTableMergeRange {
    internal IWorkTableMergeRange(int firstRow, int firstColumn, int lastRow, int lastColumn) {
        FirstRow = firstRow;
        FirstColumn = firstColumn;
        LastRow = lastRow;
        LastColumn = lastColumn;
    }

    /// <summary>Gets the one-based first row.</summary>
    public int FirstRow { get; }
    /// <summary>Gets the one-based first column.</summary>
    public int FirstColumn { get; }
    /// <summary>Gets the one-based last row.</summary>
    public int LastRow { get; }
    /// <summary>Gets the one-based last column.</summary>
    public int LastColumn { get; }
}

/// <summary>A sparse table shared by Pages, Numbers, and Keynote projections.</summary>
public sealed partial class IWorkTable {
    private readonly Dictionary<long, IWorkTableCell> _cells;
    private readonly Internal.IWorkTableBorderResolver? _borderResolver;

    internal IWorkTable(string name, int rowCount, int columnCount,
        IReadOnlyList<IWorkTableCell> cells, int headerRowCount = 0, int headerColumnCount = 0,
        int footerRowCount = 0, double? defaultRowHeight = null, double? defaultColumnWidth = null,
        IReadOnlyList<IWorkTableMergeRange>? mergedRanges = null, IWorkGeometry? geometry = null,
        string? accessibilityDescription = null, IWorkObjectIdentity? sourceIdentity = null,
        IReadOnlyList<IWorkObjectIdentity>? omittedTextUnits = null,
        IReadOnlyDictionary<int, double>? rowHeights = null,
        IReadOnlyDictionary<int, double>? columnWidths = null,
        Guid? formulaIdentifier = null, IWorkArchiveRecord? modelRecord = null, bool bodyMetadataIsComplete = true, bool? autoResizeRows = null, IWorkTableTextStyles? textStyles = null, IWorkTableFillStyles? fillStyles = null,
        IReadOnlyList<int>? hiddenRows = null, IReadOnlyList<int>? hiddenColumns = null, Internal.IWorkTableBorderResolver? borderResolver = null, IReadOnlyList<Internal.IWorkCellLayout?>? cellLayouts = null,
        bool cellStorageIsComplete = true) {
        Name = name;
        FormulaIdentifier = formulaIdentifier;
        ModelRecord = modelRecord;
        BodyMetadataIsComplete = bodyMetadataIsComplete;
        CellStorageIsComplete = cellStorageIsComplete;
        RowCount = rowCount;
        ColumnCount = columnCount;
        HeaderRowCount = headerRowCount;
        HeaderColumnCount = headerColumnCount;
        FooterRowCount = footerRowCount;
        DefaultRowHeightPoints = defaultRowHeight;
        AutoResizeRows = autoResizeRows;
        FillStyles = fillStyles ?? new IWorkTableFillStyles(null, null, null, null);
        TextStyles = textStyles ?? new IWorkTableTextStyles(null, null, null, null);
        DefaultColumnWidthPoints = defaultColumnWidth;
        RowHeightPoints = CopyDimensions(rowHeights);
        ColumnWidthPoints = CopyDimensions(columnWidths);
        HiddenRows = Array.AsReadOnly((hiddenRows ?? Array.Empty<int>()).OrderBy(index => index).ToArray());
        HiddenColumns = Array.AsReadOnly((hiddenColumns ?? Array.Empty<int>()).OrderBy(index => index).ToArray());
        MergedRanges = Array.AsReadOnly((mergedRanges ?? Array.Empty<IWorkTableMergeRange>()).ToArray());
        Geometry = geometry;
        AccessibilityDescription = accessibilityDescription;
        SourceIdentity = sourceIdentity;
        OmittedTextUnits = Array.AsReadOnly((omittedTextUnits ?? Array.Empty<IWorkObjectIdentity>()).ToArray());
        _cells = new Dictionary<long, IWorkTableCell>();
        _borderResolver = borderResolver;
        CellLayoutDefaults = Array.AsReadOnly((cellLayouts ?? new Internal.IWorkCellLayout?[4]).ToArray());
        foreach (IWorkTableCell cell in cells) _cells[Key(cell.Row, cell.Column)] = cell;
        Cells = Array.AsReadOnly(_cells.Values.OrderBy(cell => cell.Row).ThenBy(cell => cell.Column).ToArray());
    }

    internal bool BodyMetadataIsComplete { get; }
    // Absence denotes a blank only when selected sparse storage was fully read.
    // Table dimensions alone cannot establish that an unreadable tile is empty.
    internal bool CellStorageIsComplete { get; }
    internal Guid? FormulaIdentifier { get; }
    internal IWorkArchiveRecord? ModelRecord { get; }
    internal IWorkTable WithCells(IReadOnlyList<IWorkTableCell> cells) =>
        new(Name, RowCount, ColumnCount, cells, HeaderRowCount, HeaderColumnCount, FooterRowCount,
            DefaultRowHeightPoints, DefaultColumnWidthPoints, MergedRanges, Geometry, AccessibilityDescription,
            SourceIdentity, OmittedTextUnits, RowHeightPoints, ColumnWidthPoints, FormulaIdentifier, ModelRecord, BodyMetadataIsComplete, AutoResizeRows, TextStyles, FillStyles, HiddenRows, HiddenColumns, _borderResolver, CellLayoutDefaults, CellStorageIsComplete);

    /// <summary>Gets whether native table defaults or selected edges declare border formatting, including invisible or unresolved borders.</summary>
    public bool HasBorderDeclarations => _borderResolver?.HasDeclarations == true || Cells.Any(cell => cell.BorderStyle?.HasDeclarations == true);

    /// <summary>Gets effective borders at a one-based cell without materializing an empty grid.
    /// Zero-width sides explicitly clear borders. Null sides are absent or unsupported, with source diagnostics distinguishing rejected declarations.
    /// Native sparse edits resolve both neighboring cells to the same physical edge using their edit order.</summary>
    public OfficeBorderBox GetBorders(int row, int column) {
        if (row < 1 || row > RowCount) throw new ArgumentOutOfRangeException(nameof(row));
        if (column < 1 || column > ColumnCount) throw new ArgumentOutOfRangeException(nameof(column));
        return _borderResolver?.GetBorders(row, column, this) ?? default;
    }

    /// <summary>Gets supported table-region and alternating body-row fill defaults without materializing empty source cells.</summary>
    public IWorkTableFillStyles FillStyles { get; }

    /// <summary>Gets the effective supported fill at a one-based position. Selected fills, including explicit no-fill,
    /// override region defaults. Unresolved selected fills suppress defaults. Header and footer rows precede header columns. Banding applies only to body cells.</summary>
    public IWorkCellFill? GetFill(int row, int column) {
        if (row < 1 || row > RowCount) throw new ArgumentOutOfRangeException(nameof(row));
        if (column < 1 || column > ColumnCount) throw new ArgumentOutOfRangeException(nameof(column));
        IWorkTableCell? cell = GetCell(row, column);
        if (cell?.HasUnresolvedFill == true) return null;
        if (cell?.Fill != null) return cell.Fill;
        if (row <= HeaderRowCount) return FillStyles.HeaderRow;
        if (row > RowCount - FooterRowCount) return FillStyles.FooterRow;
        if (column <= HeaderColumnCount) return FillStyles.HeaderColumn;
        if ((row - HeaderRowCount) % 2 == 0 && FillStyles.BandedBody != null) return FillStyles.BandedBody;
        return FillStyles.Body;
    }

    /// <summary>Gets the qualified table-region paragraph defaults.</summary>
    public IWorkTableTextStyles TextStyles { get; }

    /// <summary>Gets the effective supported paragraph style for a one-based cell, including unstored empty cells.</summary>
    /// <remarks>A selected unresolved style remains null rather than silently using a role default.
    /// Explicit rich-text paragraph and run formatting takes precedence in destination adapters.</remarks>
    public IWorkParagraphStyle? GetParagraphStyle(int row, int column) {
        if (row < 1 || row > RowCount) throw new ArgumentOutOfRangeException(nameof(row));
        if (column < 1 || column > ColumnCount) throw new ArgumentOutOfRangeException(nameof(column));
        IWorkTableCell? cell = GetCell(row, column);
        if (cell?.HasSelectedTextStyle == true) return cell.ParagraphStyle;
        if (row <= HeaderRowCount) return TextStyles.HeaderRow;
        if (column <= HeaderColumnCount) return TextStyles.HeaderColumn;
        if (row > RowCount - FooterRowCount) return TextStyles.FooterRow;
        return TextStyles.Body;
    }

    /// <summary>Gets the source table name.</summary>
    public string Name { get; }
    /// <summary>Gets the native table-info identity, excluding auxiliary model and tile records.</summary>
    public IWorkObjectIdentity? SourceIdentity { get; }
    internal IReadOnlyList<IWorkObjectIdentity> OmittedTextUnits { get; }
    /// <summary>Gets the declared row count without allocating an equivalent dense grid.</summary>
    public int RowCount { get; }
    /// <summary>Gets the declared column count without allocating an equivalent dense grid.</summary>
    public int ColumnCount { get; }
    /// <summary>Gets the declared leading header-row count.</summary>
    public int HeaderRowCount { get; }
    /// <summary>Gets the declared leading header-column count.</summary>
    public int HeaderColumnCount { get; }
    /// <summary>Gets the declared trailing footer-row count.</summary>
    public int FooterRowCount { get; }
    internal double? DefaultRowHeightPoints { get; }
    /// <summary>Gets the default row height.</summary>
    public OfficeLength? DefaultRowHeight => IWorkUnits.FromPoints(DefaultRowHeightPoints);
    /// <summary>Gets whether native table rows grow to fit content. Null means the setting is absent or unresolved.</summary>
    public bool? AutoResizeRows { get; }
    internal double? DefaultColumnWidthPoints { get; }
    /// <summary>Gets the default column width.</summary>
    public OfficeLength? DefaultColumnWidth => IWorkUnits.FromPoints(DefaultColumnWidthPoints);
    internal IReadOnlyDictionary<int, double> RowHeightPoints { get; }
    internal IReadOnlyDictionary<int, double> ColumnWidthPoints { get; }
    private IReadOnlyDictionary<int, OfficeLength>? _rowHeights;
    private IReadOnlyDictionary<int, OfficeLength>? _columnWidths;
    /// <summary>Gets explicit row heights, keyed by one-based row position. Zero-size native entries use the default and are omitted.</summary>
    public IReadOnlyDictionary<int, OfficeLength> RowHeights => _rowHeights ??= ToLengths(RowHeightPoints);
    /// <summary>Gets explicit column widths, keyed by one-based column position. Zero-size native entries use the default and are omitted.</summary>
    public IReadOnlyDictionary<int, OfficeLength> ColumnWidths => _columnWidths ??= ToLengths(ColumnWidthPoints);
    /// <summary>Gets qualified base user-hidden rows as sorted one-based positions. Other visibility states remain in source diagnostics.</summary>
    public IReadOnlyList<int> HiddenRows { get; }
    /// <summary>Gets qualified base user-hidden columns as sorted one-based positions. Other visibility states remain in source diagnostics.</summary>
    public IReadOnlyList<int> HiddenColumns { get; }

    /// <summary>Gets the explicit height or default height of a one-based row, when known.</summary>
    public OfficeLength? GetRowHeight(int row) => IWorkUnits.FromPoints(GetRowHeightPoints(row));

    internal double? GetRowHeightPoints(int row) {
        if (row < 1 || row > RowCount) throw new ArgumentOutOfRangeException(nameof(row));
        return RowHeightPoints.TryGetValue(row, out double height) ? height : DefaultRowHeightPoints;
    }

    /// <summary>Gets the explicit width or default width of a one-based column, when known.</summary>
    public OfficeLength? GetColumnWidth(int column) => IWorkUnits.FromPoints(GetColumnWidthPoints(column));

    internal double? GetColumnWidthPoints(int column) {
        if (column < 1 || column > ColumnCount) throw new ArgumentOutOfRangeException(nameof(column));
        return ColumnWidthPoints.TryGetValue(column, out double width) ? width : DefaultColumnWidthPoints;
    }

    private static IReadOnlyDictionary<int, OfficeLength> ToLengths(IReadOnlyDictionary<int, double> points) {
        var lengths = new Dictionary<int, OfficeLength>(points.Count);
        foreach (KeyValuePair<int, double> entry in points) lengths[entry.Key] = IWorkUnits.FromPoints(entry.Value);
        return new System.Collections.ObjectModel.ReadOnlyDictionary<int, OfficeLength>(lengths);
    }

    /// <summary>Gets merged ranges in source order.</summary>
    public IReadOnlyList<IWorkTableMergeRange> MergedRanges { get; }
    /// <summary>Gets the table drawable geometry when present.</summary>
    public IWorkGeometry? Geometry { get; }
    /// <summary>Gets the source table accessibility description.</summary>
    public string? AccessibilityDescription { get; }
    /// <summary>Gets materialized value, diagnostic, or explicitly styled empty cells.</summary>
    public IReadOnlyList<IWorkTableCell> Cells { get; }

    /// <summary>Returns a materialized cell at a one-based position, or null when no value, diagnostic, or supported cell formatting is retained.</summary>
    public IWorkTableCell? GetCell(int row, int column) {
        if (row < 1 || row > RowCount) throw new ArgumentOutOfRangeException(nameof(row));
        if (column < 1 || column > ColumnCount) throw new ArgumentOutOfRangeException(nameof(column));
        return _cells.TryGetValue(Key(row, column), out IWorkTableCell? cell) ? cell : null;
    }

    internal bool HasPopulatedCoveredMergeCells() {
        return Internal.IWorkMergeRangeValidator.HasOverlapsOrCoveredCells(
            MergedRanges, Cells, ColumnCount);
    }

    private static IReadOnlyDictionary<int, double> CopyDimensions(IReadOnlyDictionary<int, double>? source) {
        var copy = new Dictionary<int, double>();
        if (source != null) foreach (var pair in source) copy.Add(pair.Key, pair.Value);
        return new System.Collections.ObjectModel.ReadOnlyDictionary<int, double>(copy);
    }

    private static long Key(int row, int column) => ((long)row << 32) | (uint)column;
}
