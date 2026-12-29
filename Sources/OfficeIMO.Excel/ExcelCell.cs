using System.Globalization;
using OfficeIMO.Spreadsheet;
using OfficeIMO.Drawing;

// Cell and range setters mirror each other, so paired overloads with optional arguments are intended.
#pragma warning disable RS0026, RS0027
namespace OfficeIMO.Excel {
    /// <summary>
    /// A worksheet cell handle: the sheet plus a 1-based row and column. It stores no cell state, so creating one
    /// in a loop allocates nothing; every member reads or writes the worksheet directly.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public readonly partial struct ExcelCell : IEquatable<ExcelCell> {
        private readonly ExcelSheet? _sheet;

        /// <summary>The most characters a worksheet cell can hold.</summary>
        public const int MaxTextLength = CoerceValueHelper.SharedStringCharacterLimit;

        /// <summary>
        /// Returns whether a value is a <see cref="decimal"/>, <see cref="long"/> or <see cref="ulong"/> with more than
        /// 15 significant digits. Excel keeps 15 significant digits, so such values are written as their exact text
        /// instead of a numeric cell.
        /// </summary>
        /// <param name="value">The value to check.</param>
        public static bool IsWideNumber(object? value) => CoerceValueHelper.TryGetWideNumberText(value, out _);

        internal ExcelCell(ExcelSheet sheet, int row, int column) {
            _sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            Row = row;
            Column = column;
        }

        /// <summary>Gets the worksheet that owns the cell.</summary>
        /// <exception cref="InvalidOperationException">The handle is <c>default</c> and has no worksheet.</exception>
        public ExcelSheet Sheet => _sheet ?? throw new InvalidOperationException("The cell handle is not attached to a worksheet. Use ExcelSheet.Cell(...).");
        /// <summary>Gets the 1-based row index.</summary>
        public int Row { get; }
        /// <summary>Gets the 1-based column index.</summary>
        public int Column { get; }
        /// <summary>Gets the A1 cell address.</summary>
        public string Address => ExcelA1.CellReference(Row, Column);

        /// <summary>
        /// Gets a typed snapshot of the cell value.
        /// </summary>
        public ExcelCellData GetValue() => Sheet.GetCellValueSnapshot(Row, Column);

        /// <summary>
        /// Gets formatted display text for the cell value.
        /// </summary>
        public string GetFormattedText(IFormatProvider? provider = null) => Sheet.GetCellFormattedText(Row, Column, provider);

        /// <summary>
        /// Gets the cell value converted to the requested type, or the type's default for a blank cell. Dates, times and
        /// durations follow the workbook's date system, and enums and GUIDs are read from their text.
        /// </summary>
        /// <exception cref="InvalidCastException">The value has no conversion to the requested type.</exception>
        /// <exception cref="FormatException">The text is not a valid value of the requested type.</exception>
        public T? GetValue<T>() => Sheet.GetCellValue<T>(Row, Column);

        /// <summary>
        /// Tries to get the cell value converted to the requested type.
        /// </summary>
        public bool TryGetValue<T>(out T? value) {
            try {
                value = GetValue<T>();
                return true;
            } catch (InvalidCastException) {
                value = default;
                return false;
            } catch (FormatException) {
                value = default;
                return false;
            } catch (OverflowException) {
                value = default;
                return false;
            } catch (ArgumentException) {
                value = default;
                return false;
            }
        }

        /// <summary>
        /// Sets the cell value, inferring the stored type. Dates and times get a date or duration number format
        /// unless the cell already has one.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(object? value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(string value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(double value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(float value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(decimal value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(int value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(long value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(short value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(uint value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(ulong value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(ushort value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(byte value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(sbyte value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        internal ExcelCell SetValue(bool value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(DateTime value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(DateTimeOffset value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(TimeSpan value) { Sheet.CellValue(Row, Column, value); return this; }
#if NET6_0_OR_GREATER
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(DateOnly value) { Sheet.CellValue(Row, Column, value); return this; }
        /// <inheritdoc cref="SetValue(object)" />
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetValue(TimeOnly value) { Sheet.CellValue(Row, Column, value); return this; }
#endif

        /// <summary>Writes a native Excel error value, such as <c>#N/A</c> or <c>#DIV/0!</c>.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetError(string errorText) { Sheet.CellError(Row, Column, errorText); return this; }

        /// <summary>
        /// Sets the cell formula while keeping any existing value as its cached result. This is not a redaction
        /// API: rebuild the workbook from approved data to remove sensitive historic content.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetFormula(string formula) {
            Sheet.CellFormula(Row, Column, formula);
            return this;
        }

        /// <summary>
        /// Clears selected cell data and metadata.
        /// </summary>
        public ExcelCell Clear(ExcelClearOptions options = ExcelClearOptions.All) {
            Sheet.ClearRange(Address + ":" + Address, options);
            return this;
        }

        /// <summary>
        /// Applies a number format to the cell.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetNumberFormat(string numberFormat) {
            ExcelTextValidation.ThrowIfUnpairedSurrogate(numberFormat, nameof(numberFormat), "Number format");
            Sheet.FormatCell(Row, Column, numberFormat);
            return this;
        }

        /// <summary>
        /// Sets or clears bold font style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetBold(bool value = true) {
            Sheet.CellBold(Row, Column, value);
            return this;
        }

        /// <summary>
        /// Sets or clears italic font style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetItalic(bool value = true) {
            Sheet.CellItalic(Row, Column, value);
            return this;
        }

        /// <summary>
        /// Sets or clears underline font style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetUnderline(bool value = true) {
            Sheet.CellUnderline(Row, Column, value);
            return this;
        }

        /// <summary>
        /// Sets the native Excel underline style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetUnderlineStyle(OfficeTextDecorationStyle? value) {
            Sheet.CellUnderline(Row, Column, value ?? OfficeTextDecorationStyle.None);
            return this;
        }

        /// <summary>
        /// Sets or clears strikethrough font style.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetStrikethrough(bool value = true) {
            Sheet.CellStrikethrough(Row, Column, value);
            return this;
        }

        /// <summary>
        /// Sets the native Excel baseline, superscript, or subscript alignment.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetBaseline(OfficeTextBaseline? value) {
            Sheet.CellVerticalTextAlignment(Row, Column, value ?? OfficeTextBaseline.Normal);
            return this;
        }

        internal ExcelCell SetVerticalTextAlignment(OfficeTextBaseline alignment) {
            Sheet.CellVerticalTextAlignment(Row, Column, alignment);
            return this;
        }

        /// <summary>Formats the cell text as superscript.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetSuperscript() => SetVerticalTextAlignment(OfficeTextBaseline.Superscript);

        /// <summary>Formats the cell text as subscript.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetSubscript() => SetVerticalTextAlignment(OfficeTextBaseline.Subscript);

        /// <summary>Restores the cell text to the normal baseline.</summary>
        internal ExcelCell SetNormalBaseline() => SetVerticalTextAlignment(OfficeTextBaseline.Normal);

        /// <summary>
        /// Changes stored text casing while preserving cell or rich-run formatting.
        /// Formulas and non-text values are left unchanged.
        /// </summary>
        public ExcelCell TransformTextCase(OfficeTextCase textCase, CultureInfo? culture = null) {
            Sheet.TransformCellTextCase(Row, Column, textCase, culture);
            return this;
        }

        /// <summary>
        /// Sets the font family name.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetFontFamily(string? value) {
            if (value is null) {
                Sheet.ClearFontProperty(Row, Column, "name");
                return this;
            }
            var fontFamily = value;
            ExcelTextValidation.ThrowIfUnpairedSurrogate(fontFamily, nameof(value), "Font name");
            Sheet.CellFontName(Row, Column, fontFamily);
            return this;
        }

        /// <summary>
        /// Sets a positive physical font size.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetFontSize(OfficeLength? value) {
            if (value is null) {
                Sheet.ClearFontProperty(Row, Column, "sz");
                return this;
            }
            var fontSize = value.Value;
            Sheet.CellFontSize(Row, Column, fontSize);
            return this;
        }

        /// <summary>
        /// Sets the font color using a hex color value.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetColor(OfficeColor? value) {
            if (value is null) {
                Sheet.ClearFontProperty(Row, Column, "color");
                return this;
            }
            var color = value.Value;
            Sheet.CellFontColor(Row, Column, color);
            return this;
        }

        /// <summary>Sets the horizontal alignment.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetHorizontalAlignment(ExcelHorizontalAlignment? value) {
            Sheet.CellAlign(Row, Column, value ?? ExcelHorizontalAlignment.General);
            return this;
        }

        /// <summary>Sets the vertical alignment.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetVerticalAlignment(ExcelVerticalAlignment? value) {
            Sheet.CellVerticalAlign(Row, Column, value ?? ExcelVerticalAlignment.Bottom);
            return this;
        }

        /// <summary>Sets or clears text wrapping.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetWrapText(bool wrapText = true) {
            Sheet.CellWrapText(Row, Column, wrapText);
            return this;
        }

        /// <summary>
        /// Sets or clears shrink-to-fit text alignment.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetShrinkToFit(bool shrinkToFit = true) {
            Sheet.CellShrinkToFit(Row, Column, shrinkToFit);
            return this;
        }

        /// <summary>
        /// Sets Excel text rotation. Use 0-90 for upward rotation, 91-180 for downward rotation, or 255 for stacked vertical text.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetTextRotation(int rotation) {
            Sheet.CellTextRotation(Row, Column, rotation);
            return this;
        }

        /// <summary>
        /// Sets the cell fill. A solid fill uses <paramref name="color"/>; another pattern draws
        /// <paramref name="patternColor"/> (automatic when null) over the <paramref name="color"/> background.
        /// Theme colors stay linked to the workbook theme.
        /// </summary>
        /// <param name="color">Solid fill colour, or the background colour behind a pattern.</param>
        /// <param name="pattern">Fill pattern; <see cref="ExcelPatternType.None"/> is not accepted.</param>
        /// <param name="patternColor">Colour of the pattern lines and dots; ignored for a solid fill.</param>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetFillColor(OfficeColor color, ExcelPatternType pattern = ExcelPatternType.Solid, OfficeColor? patternColor = null) {
            Sheet.CellFill(Row, Column, color, pattern, patternColor);
            return this;
        }

        /// <summary>Sets the indent level (0-250). A positive indent on general-aligned text also aligns it left, as Excel does.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetIndent(int indent) {
            Sheet.CellIndent(Row, Column, indent);
            return this;
        }

        /// <summary>
        /// Locks or unlocks the cell. Cells are locked by default; locking only takes effect while the worksheet is
        /// protected, so unlock the input cells of a protected sheet.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetLocked(bool locked = true) {
            Sheet.CellLocked(Row, Column, locked);
            return this;
        }

        /// <summary>Hides the cell formula from the formula bar while the worksheet is protected.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetFormulaHidden(bool hidden = true) {
            Sheet.CellFormulaHidden(Row, Column, hidden);
            return this;
        }

        /// <summary>
        /// Sets a two-color linear gradient fill using literal or theme colors.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetGradientFill(OfficeColor fromColor, OfficeColor toColor, double degree = 0) {
            Sheet.CellGradientBackground(Row, Column, fromColor, toColor, degree);
            return this;
        }

        /// <summary>
        /// Applies a border style to the cell.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetBorder(ExcelBorderStyle style, OfficeColor? color = null) {
            Sheet.CellBorder(Row, Column, style, color);
            return this;
        }

        /// <summary>Sets selected border edges while preserving other edges and cell styles.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetBorder(ExcelCellBorders borders, ExcelBorderStyle style, OfficeColor? color = null) {
            Sheet.CellBorder(Row, Column, borders, style, color);
            return this;
        }

        /// <summary>
        /// Applies diagonal borders to the cell.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetDiagonalBorder(ExcelBorderStyle style, OfficeColor? color = null, bool diagonalUp = true, bool diagonalDown = true) {
            Sheet.CellDiagonalBorder(Row, Column, style, color, diagonalUp, diagonalDown);
            return this;
        }

        /// <summary>
        /// Replaces the cell contents with rich inline text runs.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetRichText(params ExcelRichTextRun[] runs) => SetRichText((IEnumerable<ExcelRichTextRun>)runs);

        /// <summary>
        /// Replaces the cell contents with rich inline text runs.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelCell SetRichText(IEnumerable<ExcelRichTextRun> runs) {
            Sheet.SetRichText(Row, Column, runs);
            return this;
        }

        /// <summary>
        /// Gets rich inline text runs from the cell.
        /// </summary>
        public IReadOnlyList<ExcelRichTextRun> GetRichText() => Sheet.GetRichText(Row, Column);

        /// <summary>Returns whether both handles address the same cell of the same worksheet object.</summary>
        public bool Equals(ExcelCell other) => ReferenceEquals(_sheet, other._sheet) && Row == other.Row && Column == other.Column;

        /// <inheritdoc />
        public override bool Equals(object? obj) => obj is ExcelCell other && Equals(other);

        /// <inheritdoc />
        public override int GetHashCode() {
            unchecked {
                int hash = _sheet == null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_sheet);
                return (hash * 397 ^ Row) * 397 ^ Column;
            }
        }

        /// <summary>Returns whether both handles address the same cell.</summary>
        public static bool operator ==(ExcelCell left, ExcelCell right) => left.Equals(right);

        /// <summary>Returns whether the handles address different cells.</summary>
        public static bool operator !=(ExcelCell left, ExcelCell right) => !left.Equals(right);
    }

    /// <summary>
    /// Lightweight object model wrapper for an A1 range: a cell, a rectangle, whole rows or columns, or a list of
    /// such areas separated by spaces or commas.
    /// </summary>
    /// <remarks>
    /// A range with several areas formats every cell of every area and carries its conditional formatting and data
    /// validation as one rule. Operations that need one rectangle, such as merging, copying, sorting, tables, values
    /// and AutoFilter, throw for it.
    /// </remarks>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class ExcelRange {

        internal ExcelRange(ExcelSheet sheet, string address) {
            Sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            if (string.IsNullOrWhiteSpace(address)) throw new ArgumentNullException(nameof(address));

            (int r1, int c1, int r2, int c2) bounds;
            if (address.IndexOf(' ') < 0 && address.IndexOf(',') < 0) {
                bounds = ToBounds(SpreadsheetRangeReference.Parse(address, SpreadsheetAddressDialect.ExcelA1), address);
            } else {
                var areas = ParseAreas(address);
                bounds = areas[0];
                _addressOrAreas = areas.Length > 1 ? areas : null;
                foreach (var area in areas) {
                    bounds = (Math.Min(bounds.r1, area.r1), Math.Min(bounds.c1, area.c1), Math.Max(bounds.r2, area.r2), Math.Max(bounds.c2, area.c2));
                }
            }
            FirstRow = bounds.r1;
            FirstColumn = bounds.c1;
            LastRow = bounds.r2;
            LastColumn = bounds.c2;
        }

        internal ExcelRange(ExcelSheet sheet, int firstRow, int firstColumn, int lastRow, int lastColumn) {
            Sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            if (firstRow < 1 || firstRow > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(firstRow));
            if (firstColumn < 1 || firstColumn > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(firstColumn));
            if (lastRow < firstRow || lastRow > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(lastRow));
            if (lastColumn < firstColumn || lastColumn > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(lastColumn));
            FirstRow = firstRow;
            FirstColumn = firstColumn;
            LastRow = lastRow;
            LastColumn = lastColumn;
        }

        /// <summary>Gets the worksheet that owns the range.</summary>
        public ExcelSheet Sheet { get; }
        // Code that formats row by row makes a range for each, so a range stays small: one field holds the areas when
        // there are several, or else the address once something reads it.
        private object? _addressOrAreas;

        private (int r1, int c1, int r2, int c2)[]? Areas => _addressOrAreas as (int r1, int c1, int r2, int c2)[];

        /// <summary>Gets the A1 range address; areas are separated by spaces.</summary>
        public string Address {
            get {
                if (Areas is { } areas) return string.Join(" ", areas.Select(area => ToRangeAddress(area.r1, area.c1, area.r2, area.c2)));
                if (_addressOrAreas is not string address) _addressOrAreas = address = ToRangeAddress(FirstRow, FirstColumn, LastRow, LastColumn);
                return address;
            }
        }
        /// <summary>Gets the first row in the range (of all areas).</summary>
        public int FirstRow { get; }
        /// <summary>Gets the first column in the range.</summary>
        public int FirstColumn { get; }
        /// <summary>Gets the last row in the range.</summary>
        public int LastRow { get; }
        /// <summary>Gets the last column in the range.</summary>
        public int LastColumn { get; }

        /// <summary>
        /// Gets a wrapper for the top-left cell.
        /// </summary>
        public ExcelCell FirstCell => Areas == null ? new ExcelCell(Sheet, FirstRow, FirstColumn) : new ExcelCell(Sheet, Areas[0].r1, Areas[0].c1);

        /// <summary>Adds data validation rules to the range.</summary>
        public ExcelRangeDataValidationBuilder Validation() => new ExcelRangeDataValidationBuilder(this);

        /// <summary>Adds conditional formatting rules to the range.</summary>
        public ExcelRangeConditionalFormattingBuilder ConditionalFormat() => new ExcelRangeConditionalFormattingBuilder(this);

        /// <summary>
        /// Returns the AutoFilter on this range, creating it when the range has none. An existing filter on the same
        /// range keeps its criteria; a worksheet filter on another range is replaced. A table on the same range
        /// owns the filter.
        /// </summary>
        public ExcelAutoFilter AutoFilter() {
            SingleArea(nameof(AutoFilter));
            return Sheet.EnsureAutoFilter(Reference);
        }

        /// <summary>
        /// Clears selected data and metadata from the range.
        /// </summary>
        public ExcelRange Clear(ExcelClearOptions options = ExcelClearOptions.All) {
            ForEachArea(area => Sheet.ClearRange(area, options));
            return this;
        }

        /// <summary>
        /// Sorts the range by a 1-based column offset.
        /// </summary>
        public ExcelRange SortByColumn(int columnOffset, bool ascending = true, bool hasHeaderRow = true) {
            Sheet.SortRangeByColumn(SingleArea(nameof(SortByColumn)), columnOffset, ascending, hasHeaderRow);
            return this;
        }

        /// <summary>Transactionally inserts a cell block at this range.</summary>
        public ExcelMutationResult Insert(ExcelCellShiftDirection direction, ExcelMutationPlanOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
            Sheet.InsertCells(SingleArea(nameof(Insert)), direction, options, cancellationToken);

        /// <summary>Transactionally deletes this cell block.</summary>
        public ExcelMutationResult Delete(ExcelCellShiftDirection direction, ExcelMutationPlanOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
            Sheet.DeleteCells(SingleArea(nameof(Delete)), direction, options, cancellationToken);

        /// <summary>Copies this range to a destination top-left cell.</summary>
        public ExcelMutationResult CopyTo(string destinationTopLeft, ExcelMutationPlanOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
            Sheet.CopyRange(SingleArea(nameof(CopyTo)), destinationTopLeft, options, cancellationToken);

        /// <summary>Moves this range to a destination top-left cell.</summary>
        public ExcelMutationResult MoveTo(string destinationTopLeft, ExcelMutationPlanOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
            Sheet.MoveRange(SingleArea(nameof(MoveTo)), destinationTopLeft, options, cancellationToken);

        /// <summary>Copies this range to a destination with rows and columns transposed.</summary>
        public ExcelMutationResult TransposeTo(string destinationTopLeft, ExcelMutationPlanOptions? options = null, System.Threading.CancellationToken cancellationToken = default) =>
            Sheet.TransposeRange(SingleArea(nameof(TransposeTo)), destinationTopLeft, options, cancellationToken);

        /// <summary>
        /// Merges the range.
        /// </summary>
        public ExcelRange Merge() {
            Sheet.MergeRange(SingleArea(nameof(Merge)));
            return this;
        }

        /// <summary>
        /// Removes merge definitions that overlap the range.
        /// </summary>
        public ExcelRange Unmerge() {
            Sheet.UnmergeRange(SingleArea(nameof(Unmerge)));
            return this;
        }

        /// <summary>
        /// Applies a number format to every cell in the range.
        /// </summary>
        internal ExcelRange SetNumberFormat(string numberFormat) {
            ExcelTextValidation.ThrowIfUnpairedSurrogate(numberFormat, nameof(numberFormat), "Number format");
            ForEachArea(area => Sheet.FormatRange(area, numberFormat));
            return this;
        }

        /// <summary>
        /// Applies a two-color linear gradient fill to every cell in the range.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetGradientFill(OfficeColor fromColor, OfficeColor toColor, double degree = 0) {
            ForEachArea(area => Sheet.FillRangeGradient(area, fromColor, toColor, degree));
            return this;
        }

        /// <summary>
        /// Sets the fill of every cell in the range. A solid fill uses <paramref name="color"/>; another pattern draws
        /// <paramref name="patternColor"/> (automatic when null) over the <paramref name="color"/> background.
        /// Theme colors stay linked to the workbook theme.
        /// </summary>
        /// <param name="color">Solid fill colour, or the background colour behind a pattern.</param>
        /// <param name="pattern">Fill pattern; <see cref="ExcelPatternType.None"/> is not accepted.</param>
        /// <param name="patternColor">Colour of the pattern lines and dots; ignored for a solid fill.</param>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetFillColor(OfficeColor color, ExcelPatternType pattern = ExcelPatternType.Solid, OfficeColor? patternColor = null) {
            Sheet.FillCells(this, color, pattern, patternColor);
            return this;
        }

        /// <summary>Sets the indent level (0-250) of every cell in the range. A positive indent on general-aligned text also aligns it left.</summary>
        internal ExcelRange SetIndent(int indent) {
            Sheet.StyleCells(this, ExcelSheet.IndentStyle(indent));
            return this;
        }

        /// <summary>
        /// Locks or unlocks every cell in the range. Cells are locked by default; locking only takes effect while the
        /// worksheet is protected, so unlock the input cells of a protected sheet.
        /// </summary>
        internal ExcelRange SetLocked(bool locked = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Locked, locked));
            return this;
        }

        /// <summary>Hides the formulas of every cell in the range from the formula bar while the worksheet is protected.</summary>
        internal ExcelRange SetFormulaHidden(bool hidden = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.FormulaHidden, hidden));
            return this;
        }

        /// <summary>Sets the horizontal alignment of every cell in the range.</summary>
        internal ExcelRange SetHorizontalAlignment(ExcelHorizontalAlignment alignment) {
            Sheet.StyleCells(this, ExcelStyleOperation.HorizontalAlignment(alignment));
            return this;
        }

        /// <summary>Sets the vertical alignment of every cell in the range.</summary>
        internal ExcelRange SetVerticalAlignment(ExcelVerticalAlignment alignment) {
            Sheet.StyleCells(this, ExcelStyleOperation.VerticalAlignment(alignment));
            return this;
        }

        /// <summary>Sets or clears text wrapping for every cell in the range.</summary>
        internal ExcelRange SetWrapText(bool wrapText = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.WrapText, wrapText));
            return this;
        }

        /// <summary>Applies a border style to every edge of every cell in the range.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetBorder(ExcelBorderStyle style, OfficeColor? color = null) {
            if (Sheet.BorderStyle(ExcelCellBorders.All, style, color) is { } operation) Sheet.StyleCells(this, operation);
            return this;
        }

        /// <summary>Sets selected border edges of every cell in the range while preserving other edges and styles.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetBorder(ExcelCellBorders borders, ExcelBorderStyle style, OfficeColor? color = null) {
            if (Sheet.BorderStyle(borders, style, color) is { } operation) Sheet.StyleCells(this, operation);
            return this;
        }

        /// <summary>Applies diagonal borders to every cell in the range.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetDiagonalBorder(ExcelBorderStyle style, OfficeColor? color = null, bool diagonalUp = true, bool diagonalDown = true) {
            Sheet.StyleCells(this, Sheet.DiagonalBorderStyle(style, color, diagonalUp, diagonalDown));
            return this;
        }

        /// <summary>
        /// Applies a font color to every cell in the range.
        /// </summary>
        internal ExcelRange SetColor(OfficeColor? value) {
            if (value is null) {
                Sheet.StyleCells(this, ExcelStyleOperation.ClearFontProperty("color"));
                return this;
            }
            var color = value.Value;
            Sheet.StyleCells(this, Sheet.FontColorStyle(color));
            return this;
        }

        /// <summary>
        /// Applies a font family name to every cell in the range.
        /// </summary>
        internal ExcelRange SetFontFamily(string? value) {
            if (value is null) {
                Sheet.StyleCells(this, ExcelStyleOperation.ClearFontProperty("name"));
                return this;
            }
            var fontFamily = value;
            ExcelTextValidation.ThrowIfUnpairedSurrogate(fontFamily, nameof(value), "Font name");
            if (!string.IsNullOrWhiteSpace(fontFamily)) Sheet.StyleCells(this, ExcelStyleOperation.FontName(fontFamily));
            return this;
        }

        /// <summary>
        /// Applies a positive physical font size to every cell in the range.
        /// </summary>
        internal ExcelRange SetFontSize(OfficeLength? value) {
            if (value is null) {
                Sheet.StyleCells(this, ExcelStyleOperation.ClearFontProperty("sz"));
                return this;
            }
            var fontSize = value.Value;
            if (fontSize <= OfficeLength.Zero) throw new ArgumentOutOfRangeException(nameof(value), "Font size must be positive.");
            Sheet.StyleCells(this, ExcelStyleOperation.FontSize(fontSize));
            return this;
        }

        /// <summary>
        /// Sets or clears bold font style for every cell in the range.
        /// </summary>
        internal ExcelRange SetBold(bool bold = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Bold, bold));
            return this;
        }

        /// <summary>Sets or clears italic font style for every cell in the range.</summary>
        internal ExcelRange SetItalic(bool italic = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Italic, italic));
            return this;
        }

        /// <summary>Sets or clears single underline font style for every cell in the range.</summary>
        internal ExcelRange SetUnderline(bool underline = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Underline(underline));
            return this;
        }

        /// <summary>Sets the native Excel underline style for every cell in the range.</summary>
        internal ExcelRange SetUnderline(OfficeTextDecorationStyle underlineStyle) {
            Sheet.StyleCells(this, ExcelStyleOperation.Underline(underlineStyle));
            return this;
        }

        /// <summary>Sets or clears strikethrough font style for every cell in the range.</summary>
        internal ExcelRange SetStrikethrough(bool strikethrough = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.Strike, strikethrough));
            return this;
        }

        /// <summary>Sets the native Excel baseline, superscript, or subscript alignment for every cell in the range.</summary>
        internal ExcelRange SetVerticalTextAlignment(OfficeTextBaseline alignment) {
            Sheet.StyleCells(this, ExcelStyleOperation.VerticalTextAlignment(alignment));
            return this;
        }

        /// <summary>Formats every cell in the range as superscript.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetSuperscript() => SetVerticalTextAlignment(OfficeTextBaseline.Superscript);

        /// <summary>Formats every cell in the range as subscript.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelRange SetSubscript() => SetVerticalTextAlignment(OfficeTextBaseline.Subscript);

        /// <summary>Restores every cell in the range to the normal baseline.</summary>
        internal ExcelRange SetBaseline() => SetVerticalTextAlignment(OfficeTextBaseline.Normal);

        /// <summary>
        /// Changes stored text casing in text cells while preserving cell and rich-run formatting.
        /// Formulas and non-text values are left unchanged.
        /// </summary>
        public ExcelRange TransformTextCase(OfficeTextCase textCase, CultureInfo? culture = null) {
            ForEachCell((row, column) => Sheet.TransformCellTextCase(row, column, textCase, culture));
            return this;
        }

        /// <summary>
        /// Sets or clears shrink-to-fit text alignment for every cell in the range.
        /// </summary>
        internal ExcelRange SetShrinkToFit(bool shrinkToFit = true) {
            Sheet.StyleCells(this, ExcelStyleOperation.Flagged(ExcelStyleOperationKind.ShrinkToFit, shrinkToFit));
            return this;
        }

        /// <summary>
        /// Sets Excel text rotation for every cell in the range.
        /// </summary>
        internal ExcelRange SetTextRotation(int rotation) {
            Sheet.StyleCells(this, ExcelSheet.TextRotationStyle(rotation));
            return this;
        }

        /// <summary>The number of rectangular areas in the range.</summary>
        internal int AreaCount => Areas?.Length ?? 1;

        /// <summary>The bounds of one rectangular area of the range.</summary>
        internal (int r1, int c1, int r2, int c2) Area(int index) =>
            Areas == null ? (FirstRow, FirstColumn, LastRow, LastColumn) : Areas[index];

        // Edits each cell under one write lock, for changes that depend on the cell's own content.
        private void ForEachCell(Action<int, int> apply) {
            Sheet.RangeEdit(() => {
                if (Areas == null) {
                    ApplyArea(FirstRow, FirstColumn, LastRow, LastColumn, apply);
                    return;
                }

                foreach (var area in Areas) ApplyArea(area.r1, area.c1, area.r2, area.c2, apply);
            });
        }

        private static void ApplyArea(int firstRow, int firstColumn, int lastRow, int lastColumn, Action<int, int> apply) {
            for (int row = firstRow; row <= lastRow; row++) {
                for (int column = firstColumn; column <= lastColumn; column++) {
                    apply(row, column);
                }
            }
        }

        private void ForEachArea(Action<string> apply) {
            if (Areas == null) {
                apply(Address);
                return;
            }

            foreach (var area in Areas) apply(ToRangeAddress(area.r1, area.c1, area.r2, area.c2));
        }

        /// <summary>The range as a reference list for rules, writing single cells without a ":" end.</summary>
        internal string Reference {
            get {
                if (Areas == null) return CompactReference(FirstRow, FirstColumn, LastRow, LastColumn);
                return string.Join(" ", Areas.Select(area => CompactReference(area.r1, area.c1, area.r2, area.c2)));
            }
        }

        private static string CompactReference(int r1, int c1, int r2, int c2) =>
            r1 == r2 && c1 == c2 ? ExcelA1.CellReference(r1, c1) : ToRangeAddress(r1, c1, r2, c2);

        internal string SingleArea(string operation) {
            if (Areas != null) {
                throw new InvalidOperationException($"{operation} needs one rectangular range; '{Address}' has {Areas.Length} areas.");
            }

            return Address;
        }

        private static (int r1, int c1, int r2, int c2)[] ParseAreas(string address) {
            var sequence = SpreadsheetReferenceSequence.Parse(address, SpreadsheetAddressDialect.ExcelA1);
            var areas = new (int r1, int c1, int r2, int c2)[sequence.References.Count];
            for (int index = 0; index < areas.Length; index++) {
                areas[index] = ToBounds(sequence.References[index], address);
            }

            return areas;
        }

        private static (int r1, int c1, int r2, int c2) ToBounds(SpreadsheetRangeReference syntax, string address) {
            if (syntax.Start.SheetName != null || syntax.End?.SheetName != null)
                throw new ArgumentException("Range must not qualify a different worksheet.", nameof(address));
            var end = syntax.End ?? syntax.Start;
            int r1, c1, r2, c2;
            if (syntax.Start.IsCell && end.IsCell) {
                r1 = checked((int)syntax.Start.Row!.Value); c1 = syntax.Start.Column!.Value;
                r2 = checked((int)end.Row!.Value); c2 = end.Column!.Value;
            } else if (syntax.Start.Column.HasValue && end.Column.HasValue && !syntax.Start.Row.HasValue && !end.Row.HasValue) {
                r1 = 1; c1 = syntax.Start.Column.Value; r2 = ExcelA1.MaxRows; c2 = end.Column.Value;
            } else if (syntax.Start.Row.HasValue && end.Row.HasValue && !syntax.Start.Column.HasValue && !end.Column.HasValue) {
                r1 = checked((int)syntax.Start.Row.Value); c1 = 1; r2 = checked((int)end.Row.Value); c2 = ExcelA1.MaxColumns;
            } else {
                throw new ArgumentException("Range must be a cell, a rectangle, whole rows or whole columns.", nameof(address));
            }

            if (r1 > r2) (r1, r2) = (r2, r1);
            if (c1 > c2) (c1, c2) = (c2, c1);
            if (r1 < 1 || r2 > ExcelA1.MaxRows || c1 < 1 || c2 > ExcelA1.MaxColumns)
                throw new ArgumentOutOfRangeException(nameof(address), $"Range '{address}' is outside the worksheet.");
            return (r1, c1, r2, c2);
        }

        private static string ToRangeAddress(int r1, int c1, int r2, int c2) => ExcelA1.RangeReference(r1, c1, r2, c2);
    }

    /// <summary>
    /// Lightweight object model wrapper for an Excel table.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class ExcelTable {
        internal ExcelTable(ExcelSheet sheet, string nameOrRange) {
            Sheet = sheet ?? throw new ArgumentNullException(nameof(sheet));
            NameOrRange = string.IsNullOrWhiteSpace(nameOrRange) ? throw new ArgumentNullException(nameof(nameOrRange)) : nameOrRange;
        }

        /// <summary>Gets the worksheet that owns the table.</summary>
        public ExcelSheet Sheet { get; }
        /// <summary>Gets the table name, display name, or A1 range used to locate the table.</summary>
        public string NameOrRange { get; }
        /// <summary>Gets the table range when it can be resolved.</summary>
        public string? Range => Sheet.GetTableRange(NameOrRange) ?? (ExcelA1.TryParseRange(NameOrRange, out _, out _, out _, out _) ? NameOrRange : null);

        /// <summary>
        /// Returns the table as a range wrapper.
        /// </summary>
        public ExcelRange AsRange() {
            string? range = Range;
            if (range == null) {
                throw new InvalidOperationException($"Table '{NameOrRange}' was not found on worksheet '{Sheet.Name}'.");
            }

            return Sheet.Range(range);
        }

        /// <summary>Gets the table name.</summary>
        public string Name => Sheet.ResolveTableName(NameOrRange);

        private ExcelTableInfo Info {
            get {
                string name = Name;
                foreach (ExcelTableInfo table in Sheet.GetTables()) {
                    if (string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase)) return table;
                }
                throw new InvalidOperationException($"Table '{NameOrRange}' was not found on worksheet '{Sheet.Name}'.");
            }
        }

        /// <summary>Gets or sets the built-in table style; <see cref="ExcelTableStyle.None"/> when the table has no style or a custom one.</summary>
        public ExcelTableStyle Style {
            get => TryParseStyle(Info.StyleName, out ExcelTableStyle style) ? style : ExcelTableStyle.None;
            set => Sheet.SetTableStyle(NameOrRange, value);
        }

        /// <summary>Gets or sets whether the first column is emphasised.</summary>
        public bool FirstColumn {
            get => Info.FirstColumn;
            set => Sheet.SetTableStyle(NameOrRange, null, firstColumn: value);
        }

        /// <summary>Gets or sets whether the last column is emphasised.</summary>
        public bool LastColumn {
            get => Info.LastColumn;
            set => Sheet.SetTableStyle(NameOrRange, null, lastColumn: value);
        }

        /// <summary>Gets or sets whether rows are banded.</summary>
        public bool BandedRows {
            get => Info.BandedRows;
            set => Sheet.SetTableStyle(NameOrRange, null, bandedRows: value);
        }

        /// <summary>Gets or sets whether columns are banded.</summary>
        public bool BandedColumns {
            get => Info.BandedColumns;
            set => Sheet.SetTableStyle(NameOrRange, null, bandedColumns: value);
        }

        /// <summary>Gets whether the table has a header row.</summary>
        public bool HasHeaderRow => Info.HasHeaderRow;

        /// <summary>Gets whether the table shows a totals row.</summary>
        public bool HasTotalsRow => Info.TotalsRowShown;

        /// <summary>Gets the table columns in order, with their totals functions and calculated formulas.</summary>
        public IReadOnlyList<ExcelTableColumnInfo> Columns => Info.Columns;

        private static bool TryParseStyle(string? name, out ExcelTableStyle style) {
            style = ExcelTableStyle.None;
            return !string.IsNullOrEmpty(name) && Enum.TryParse(name, ignoreCase: false, out style) && Enum.IsDefined(typeof(ExcelTableStyle), style);
        }

        /// <summary>
        /// Removes the table definition from the worksheet. The cell values stay as plain cells, and this handle cannot be used afterwards.
        /// </summary>
        /// <returns>True when the table was found and removed.</returns>
        public bool Remove() => Sheet.RemoveTable(NameOrRange);

        /// <summary>
        /// Applies totals row functions by header name.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal ExcelTable SetTotals(IDictionary<string, ExcelTableTotalsFunction> byHeader) {
            Sheet.SetTableTotalsByName(NameOrRange, byHeader);
            return this;
        }

        /// <summary>
        /// Clears totals row settings from the table.
        /// </summary>
        public ExcelTable ClearTotals() {
            Sheet.ClearTableTotals(NameOrRange);
            return this;
        }

        /// <summary>
        /// Makes a column a calculated column: the formula is entered once for the whole column, as Excel does when a
        /// formula is typed into a table column. Every data row gets it, and rows added later through
        /// <see cref="AppendDataTable"/> or <see cref="Resize"/> get it in the cells they leave empty.
        /// </summary>
        /// <param name="headerName">Header name of the column.</param>
        /// <param name="formula">
        /// The formula for one row, for example <c>=[@Qty]*[@Price]</c>. This-row references (<c>[@Qty]</c>) and
        /// unqualified column references (<c>[Qty]</c>) are stored as Excel stores them, qualified with the table name.
        /// </param>
        public ExcelTable CalculatedColumn(string headerName, string formula) {
            Sheet.SetTableCalculatedColumn(NameOrRange, headerName, formula);
            return this;
        }

        /// <summary>
        /// Stops a column being a calculated column and clears the cells that still hold its formula. Values written
        /// over the column are kept.
        /// </summary>
        /// <param name="headerName">Header name of the column.</param>
        public ExcelTable ClearCalculatedColumn(string headerName) {
            Sheet.ClearTableCalculatedColumn(NameOrRange, headerName);
            return this;
        }

        /// <summary>Renames this table and its workbook references.</summary>
        public ExcelTable Rename(string newName, ExcelTableNameValidationMode validationMode = ExcelTableNameValidationMode.Strict) {
            return new ExcelTable(Sheet, Sheet.RenameTable(NameOrRange, newName, validationMode));
        }

        /// <summary>Replaces the table's ordered column schema and optionally resizes its range.</summary>
        public ExcelTable SetSchema(IReadOnlyList<string> columnNames, string? newRange = null) {
            string stableName = Sheet.ResolveTableName(NameOrRange);
            Sheet.SetTableSchema(stableName, columnNames, newRange);
            return new ExcelTable(Sheet, stableName);
        }

        /// <summary>Resizes the table, preserving current column names where possible.</summary>
        public ExcelTable Resize(string newRange) {
            string stableName = Sheet.ResolveTableName(NameOrRange);
            Sheet.ResizeTable(stableName, newRange);
            return new ExcelTable(Sheet, stableName);
        }

        /// <summary>
        /// Appends rows from a data table to the Excel table.
        /// </summary>
        public ExcelTable AppendDataTable(System.Data.DataTable table) {
            Sheet.AppendDataTableToTable(table, NameOrRange);
            return this;
        }

        /// <summary>
        /// Sorts table rows by a 1-based column offset.
        /// </summary>
        public ExcelTable SortByColumn(int columnOffset, bool ascending = true) {
            AsRange().SortByColumn(columnOffset, ascending, hasHeaderRow: true);
            return this;
        }

        /// <summary>
        /// Resolves a data-column range in this table by its header text.
        /// </summary>
        public ExcelRange Column(string headerName, bool includeHeaderRow = false, bool normalizeHeader = true) {
            string range = Sheet.GetColumnRangeByHeader(headerName, NameOrRange, headerRow: 0, includeHeaderRow, normalizeHeader);
            return Sheet.Range(range);
        }
    }

}
#pragma warning restore RS0026, RS0027
