using System.Collections.Concurrent;

namespace OfficeIMO.Excel {
    /// <summary>
    /// One style change written to a cell, as one of the model's cell style methods applies it. Operations are shared
    /// up to a bound: the same change with the same arguments is one instance, so recording it allocates nothing, and the
    /// owned save can remember what it derived from each.
    /// </summary>
    internal sealed class ExcelStyleOperation {
        private static readonly ConcurrentDictionary<Key, ExcelStyleOperation> Cache = new();
        // Fonts, colors and number formats are open-ended, so past this many shared operations new ones are not kept;
        // they still apply, and the stylesheet still reuses equal entries.
        private const int CacheLimit = 4096;
        private static int _cached;

        internal ExcelStyleOperation(StyleKey derivationKey, object? source = null) {
            DerivationKey = derivationKey;
            Source = source;
        }

        internal ExcelStyleOperationKind Kind => DerivationKey.Kind;
        internal bool Flag => DerivationKey.Flag;
        /// <summary>A token or text argument: an underline or alignment token, a font name or a number format.</summary>
        internal string? Text => DerivationKey.Text;
        internal double Number => DerivationKey.Number;
        internal ExcelStyleColor? Color => DerivationKey.ColorAttribute is string attribute
            ? new ExcelStyleColor(attribute, DerivationKey.ColorValue!) : null;
        internal ExcelCellBorders Borders => DerivationKey.Borders;
        /// <summary>The argument the caller passed, for applying the change through the model when the package opens.</summary>
        private object? Source { get; }

        /// <summary>The automatic date format a date value takes.</summary>
        internal static readonly ExcelStyleOperation Date = new(new StyleKey(ExcelStyleOperationKind.Date, false, null, 0D, null, null, ExcelCellBorders.None));

        /// <summary>The arguments that affect stylesheet derivation, regardless of how the model replays the operation.</summary>
        internal StyleKey DerivationKey { get; }

        internal readonly record struct StyleKey(ExcelStyleOperationKind Kind, bool Flag, string? Text, double Number,
            string? ColorAttribute, string? ColorValue, ExcelCellBorders Borders);

        // A theme-role color and a literal can resolve to the same ARGB and still replay differently through the model.
        private readonly record struct Key(StyleKey Style, object? Source);

        private static ExcelStyleOperation Get(ExcelStyleOperationKind kind, bool flag = false, string? text = null, double number = 0,
            ExcelStyleColor? color = null, ExcelCellBorders borders = ExcelCellBorders.None, object? source = null) {
            var key = new Key(new StyleKey(kind, flag, text, number, color?.Attribute, color?.Value, borders), source);
            if (Cache.TryGetValue(key, out ExcelStyleOperation? known)) return known;
            var operation = new ExcelStyleOperation(key.Style, source);
            if (Volatile.Read(ref _cached) >= CacheLimit) return operation;
            if (Cache.TryAdd(key, operation)) {
                Interlocked.Increment(ref _cached);
                return operation;
            }
            return Cache.TryGetValue(key, out known) ? known : operation;
        }

        // On and off changes have no other argument, so each is found by its position.
        private static readonly ExcelStyleOperation?[] FlagChanges = new ExcelStyleOperation?[((int)ExcelStyleOperationKind.FormulaHidden + 1) * 2];

        internal static ExcelStyleOperation Flagged(ExcelStyleOperationKind kind, bool flag) =>
            FlagChanges[(int)kind * 2 + (flag ? 1 : 0)] ??= Get(kind, flag);

        internal static ExcelStyleOperation Underline(bool underline) => Get(ExcelStyleOperationKind.Underline, text: underline ? string.Empty : null, source: underline);

        internal static ExcelStyleOperation Underline(OfficeTextDecorationStyle style) =>
            Get(ExcelStyleOperationKind.Underline, text: style == OfficeTextDecorationStyle.None ? null : style.ToOpenXmlToken(), source: style);

        internal static ExcelStyleOperation VerticalTextAlignment(OfficeTextBaseline alignment) =>
            Get(ExcelStyleOperationKind.VerticalTextAlignment, text: alignment.ToOpenXmlToken(), source: alignment);

        internal static ExcelStyleOperation ClearFontProperty(string name) => Get(ExcelStyleOperationKind.ClearFontProperty, text: name);

        internal static ExcelStyleOperation FontName(string fontName) => Get(ExcelStyleOperationKind.FontName, text: fontName);

        private static readonly ExcelRecentStyleOperations<OfficeLength> FontSizes = new();

        internal static ExcelStyleOperation FontSize(OfficeLength size) {
            if (FontSizes.TryGet(size, null, out ExcelStyleOperation? known)) return known!;
            return FontSizes.Keep(size, null, Get(ExcelStyleOperationKind.FontSize, number: size.ToPoints(), source: size));
        }

        internal static ExcelStyleOperation FontColor(ExcelStyleColor color, OfficeColor source) => Get(ExcelStyleOperationKind.FontColor, color: color, source: source);

        internal static ExcelStyleOperation Fill(ExcelStyleColor color, object source) => Get(ExcelStyleOperationKind.Fill, color: color, source: source);

        internal static ExcelStyleOperation Border(ExcelCellBorders borders, ExcelBorderStyle style, ExcelStyleColor? color, OfficeColor? source) =>
            Get(ExcelStyleOperationKind.Border, text: style.ToOpenXmlToken(), color: color, borders: borders, source: (style, source));

        internal static ExcelStyleOperation NumberFormat(string code) => Get(ExcelStyleOperationKind.NumberFormat, text: code);

        internal static ExcelStyleOperation HorizontalAlignment(ExcelHorizontalAlignment alignment) =>
            Get(ExcelStyleOperationKind.HorizontalAlignment, text: alignment.ToOpenXmlToken(), source: alignment);

        internal static ExcelStyleOperation VerticalAlignment(ExcelVerticalAlignment alignment) =>
            Get(ExcelStyleOperationKind.VerticalAlignment, text: alignment.ToOpenXmlToken(), source: alignment);

        internal static ExcelStyleOperation TextRotation(int rotation) => Get(ExcelStyleOperationKind.TextRotation, number: rotation);

        internal static ExcelStyleOperation Indent(int indent) => Get(ExcelStyleOperationKind.Indent, number: indent);

        /// <summary>Applies the change through the model, as the style method it came from would have.</summary>
        internal void Replay(ExcelSheet sheet, int row, int column) {
            switch (Kind) {
                case ExcelStyleOperationKind.Bold: sheet.CellBold(row, column, Flag); break;
                case ExcelStyleOperationKind.Italic: sheet.CellItalic(row, column, Flag); break;
                case ExcelStyleOperationKind.Strike: sheet.CellStrikethrough(row, column, Flag); break;
                case ExcelStyleOperationKind.WrapText: sheet.CellWrapText(row, column, Flag); break;
                case ExcelStyleOperationKind.ShrinkToFit: sheet.CellShrinkToFit(row, column, Flag); break;
                case ExcelStyleOperationKind.Underline:
                    if (Source is OfficeTextDecorationStyle style) sheet.CellUnderline(row, column, style);
                    else sheet.CellUnderline(row, column, Text != null);
                    break;
                case ExcelStyleOperationKind.VerticalTextAlignment:
                    sheet.CellVerticalTextAlignment(row, column, (OfficeTextBaseline)Source!);
                    break;
                case ExcelStyleOperationKind.ClearFontProperty: sheet.ClearFontProperty(row, column, Text!); break;
                case ExcelStyleOperationKind.FontName: sheet.CellFontName(row, column, Text!); break;
                case ExcelStyleOperationKind.FontSize: sheet.CellFontSize(row, column, (OfficeLength)Source!); break;
                case ExcelStyleOperationKind.FontColor: sheet.CellFontColor(row, column, (OfficeColor)Source!); break;
                case ExcelStyleOperationKind.Fill:
                    if (Source is string hex) sheet.CellBackground(row, column, hex);
                    else sheet.CellBackground(row, column, (OfficeColor)Source!);
                    break;
                case ExcelStyleOperationKind.Border:
                    var (borderStyle, borderColor) = ((ExcelBorderStyle, OfficeColor?))Source!;
                    sheet.CellBorder(row, column, Borders, borderStyle, borderColor);
                    break;
                case ExcelStyleOperationKind.NumberFormat: sheet.FormatCell(row, column, Text!); break;
                case ExcelStyleOperationKind.HorizontalAlignment: sheet.CellAlign(row, column, (ExcelHorizontalAlignment)Source!); break;
                case ExcelStyleOperationKind.VerticalAlignment: sheet.CellVerticalAlign(row, column, (ExcelVerticalAlignment)Source!); break;
                case ExcelStyleOperationKind.TextRotation: sheet.CellTextRotation(row, column, (int)Number); break;
                case ExcelStyleOperationKind.Indent: sheet.CellIndent(row, column, (int)Number); break;
                case ExcelStyleOperationKind.Locked: sheet.CellLocked(row, column, Flag); break;
                case ExcelStyleOperationKind.FormulaHidden: sheet.CellFormulaHidden(row, column, Flag); break;
                default: throw new InvalidOperationException("A recorded style change has no model method.");
            }
        }
    }
}
