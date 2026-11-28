using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordRunFormatting {
    private static readonly AsyncLocal<RunPaintConversion?> RunPaintConversions = new();

    /// <summary>Caches read-only table and style information for one conversion.</summary>
    internal static IDisposable BeginConversionScope(CancellationToken cancellationToken = default) {
        RunPaintConversion? previous = RunPaintConversions.Value;
        RunPaintConversions.Value = new RunPaintConversion(cancellationToken);
        return new RunPaintScope(previous);
    }

    private sealed class RunPaintConversion {
        internal RunPaintConversion(CancellationToken cancellationToken) => CancellationToken = cancellationToken;

        internal readonly CancellationToken CancellationToken;
        internal readonly Dictionary<WordDocument, OfficeXmlNode> StylesRoots = new();
        internal readonly Dictionary<WordDocument, OfficeXmlNode> ColorSchemes = new();
        internal readonly Dictionary<OfficeXmlNode, TableRunPaintState> Tables = new();
        internal readonly Dictionary<(OfficeXmlNode Styles, string? StyleId, string Type), OfficeXmlNode[]> StyleChains = new();
        internal readonly Dictionary<(RunPaintKey Run, string? TableHighlight), string?> RunHighlights = new();
        internal readonly Dictionary<RunPaintKey, string?> RunShadings = new();
    }

    // The paragraph supplies the table context, paragraph style and document defaults.
    private readonly record struct RunPaintKey(OfficeXmlNode Direct, string? CharacterStyleId, OfficeXmlNode Paragraph);

    private static OfficeXmlNode GetStylesRoot(WordDocument? document) {
        if (document == null) return default;
        RunPaintConversion? conversion = RunPaintConversions.Value;
        if (conversion == null) return Read();
        lock (conversion.StylesRoots) {
            if (!conversion.StylesRoots.TryGetValue(document, out OfficeXmlNode root)) {
                root = Read();
                conversion.StylesRoots.Add(document, root);
            }
            return root;
        }

        OfficeXmlNode Read() => WordPackageView.For(document).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default;
    }

    private static IEnumerable<OfficeXmlNode> GetStyleChain(OfficeXmlNode styles, string? styleId, string expectedType) {
        RunPaintConversion? conversion = RunPaintConversions.Value;
        if (conversion == null) return ReadStyleChain(styles, styleId, expectedType);
        lock (conversion.StyleChains) {
            var key = (styles, styleId, expectedType);
            if (!conversion.StyleChains.TryGetValue(key, out OfficeXmlNode[]? chain)) {
                chain = ReadStyleChain(styles, styleId, expectedType).ToArray();
                conversion.StyleChains.Add(key, chain);
            }
            return chain;
        }
    }

    private static IEnumerable<OfficeXmlNode> ReadStyleChain(OfficeXmlNode styles, string? styleId, string expectedType) {
        IEnumerable<OfficeXmlNode> definitions = styles.SelectedChildren().Where(node => node.Is(WordXml.W, "style"));
        if (string.IsNullOrWhiteSpace(styleId)) {
            styleId = definitions.FirstOrDefault(style => style.WAttr("type") == expectedType &&
                ParseOnOff(style.WAttr("default")) == true).WAttr("styleId");
        }
        var visited = new HashSet<string>(StringComparer.Ordinal);
        while (!string.IsNullOrWhiteSpace(styleId) && visited.Add(styleId!)) {
            OfficeXmlNode style = definitions.FirstOrDefault(node =>
                node.WAttr("styleId") == styleId && (node.WAttr("type") ?? expectedType) == expectedType);
            if (style.IsNone) yield break;
            yield return style;
            styleId = style.WChild("basedOn").WVal();
        }
    }

    private sealed class RunPaintScope : IDisposable {
        private readonly RunPaintConversion? _previous;
        private bool _disposed;
        internal RunPaintScope(RunPaintConversion? previous) => _previous = previous;
        public void Dispose() {
            if (_disposed) return;
            RunPaintConversions.Value = _previous;
            _disposed = true;
        }
    }

    private static TableRunPaintState GetTableRunPaintState(OfficeXmlNode table, OfficeXmlNode styles) {
        RunPaintConversion? conversion = RunPaintConversions.Value;
        if (conversion == null) return new TableRunPaintState(table, styles, default);
        lock (conversion.Tables) {
            if (!conversion.Tables.TryGetValue(table, out TableRunPaintState? state)) {
                state = new TableRunPaintState(table, styles, conversion.CancellationToken);
                conversion.Tables.Add(table, state);
            }
            return state;
        }
    }

    private sealed class TableRunPaintState {
        internal readonly OfficeXmlNode[] Chain;
        internal readonly OfficeXmlNode[] RunChain;
        internal readonly Dictionary<OfficeXmlNode, (int Row, int Column, int Span)> Cells = new();
        internal readonly int Mask, HeaderRows, FooterStart, ColumnCount, RowCount;
        internal readonly int RowBandSize, ColumnBandSize;
        internal readonly bool HasConditionalFormatting;

        internal TableRunPaintState(OfficeXmlNode table, OfficeXmlNode styles, CancellationToken token) {
            OfficeXmlNode tableProperties = table.WChild("tblPr");
            RunChain = GetStyleChain(styles, tableProperties.WChild("tblStyle").WVal(), "table").ToArray();
            Chain = RunChain.TakeWhile(style => !IsBuiltInNormalTableStyle(style.WAttr("styleId"))).ToArray();
            RowBandSize = ReadBandSize("tblStyleRowBandSize");
            ColumnBandSize = ReadBandSize("tblStyleColBandSize");
            HasConditionalFormatting = RunChain.Any(style => style.WElements("tblStylePr").Any(HasFormatting));
            bool hasTableBorders = !tableProperties.WChild("tblBorders").IsNone ||
                Chain.Any(style => !style.WChild("tblPr").WChild("tblBorders").IsNone);
            if (!HasConditionalFormatting && !hasTableBorders) return;

            Mask = ReadTableLook(tableProperties.WChild("tblLook"));
            OfficeXmlNode[] rows = TableChildren(table, "tr").ToArray();
            RowCount = rows.Length;
            bool inHeader = true;
            int maximumColumns = 0;
            for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
                token.ThrowIfCancellationRequested();
                OfficeXmlNode row = rows[rowIndex];
                OfficeXmlNode properties = row.WChild("trPr");
                if (inHeader && properties.WChild("tblHeader").OnOff() == true) HeaderRows++;
                else inHeader = false;
                int column = Math.Max(0, properties.WChild("gridBefore").WInt32("val") ?? 0);
                OfficeXmlNode[] cells = TableChildren(row, "tc").ToArray();
                for (int index = 0; index < cells.Length; index++) {
                    if ((Cells.Count & 255) == 0) token.ThrowIfCancellationRequested();
                    int width = GridWidth(cells[index]);
                    int span = width;
                    if (width == 1 && cells[index].WChild("tcPr").WChild("hMerge").WVal() == "restart") {
                        for (int continuation = index + 1; continuation < cells.Length; continuation++) {
                            OfficeXmlNode merge = cells[continuation].WChild("tcPr").WChild("hMerge");
                            if (merge.IsNone || merge.WVal() == "restart") break;
                            span = checked(span + GridWidth(cells[continuation]));
                        }
                    }
                    Cells.Add(cells[index], (rowIndex, column, span));
                    column = checked(column + width);
                }
                column = checked(column + Math.Max(0, properties.WChild("gridAfter").WInt32("val") ?? 0));
                maximumColumns = Math.Max(maximumColumns, column);
            }
            if ((Mask & 0x0020) != 0) HeaderRows = Math.Max(HeaderRows, 1);
            FooterStart = (Mask & 0x0040) != 0 && rows.Length > HeaderRows ? rows.Length - 1 : rows.Length;
            int declaredColumns = table.WChild("tblGrid").WElements("gridCol").Count();
            ColumnCount = declaredColumns > 0 ? declaredColumns : maximumColumns;
        }

        private int ReadBandSize(string name) =>
            Chain.Select(style => style.WChild("tblPr").WChild(name).WInt32("val")).FirstOrDefault(size => size.HasValue) ?? 1;

        private static bool HasFormatting(OfficeXmlNode conditional) {
            OfficeXmlNode cell = conditional.WChild("tcPr");
            return conditional.WChild("rPr").FirstChild.Exists || !cell.WChild("shd").IsNone || !cell.WChild("tcBorders").IsNone;
        }

        private static int GridWidth(OfficeXmlNode cell) =>
            Math.Max(1, cell.WChild("tcPr").WChild("gridSpan").WInt32("val") ?? 1);
    }

    private static IEnumerable<OfficeXmlNode> TableChildren(OfficeXmlNode table, string name, int depth = 0) {
        if (depth >= 128) throw new InvalidDataException("Word table container nesting exceeds the supported depth.");
        foreach (OfficeXmlNode child in table.SelectedChildren()) {
            if (child.NamespaceId != WordXml.W) continue;
            if (child.LocalName == name) yield return child;
            if (child.LocalName is "sdt" or "sdtContent" or "customXml")
                foreach (OfficeXmlNode item in TableChildren(child, name, depth + 1)) yield return item;
        }
    }

    private static int ReadTableLook(OfficeXmlNode look) {
        string[] names = { "firstRow", "lastRow", "firstColumn", "lastColumn", "noHBand", "noVBand" };
        if (names.Any(name => look.HasAttribute(WordXml.W, name))) {
            int mask = 0x07E0;
            for (int index = 0; index < names.Length; index++) {
                if (ParseOnOff(look.WAttr(names[index])) == false) mask &= ~(0x20 << index);
            }
            return mask;
        }
        string? packed = look.WVal();
        if (string.IsNullOrWhiteSpace(packed)) return 0x04A0;
        return int.TryParse(packed, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int value) ? value : 0;
    }

    private static bool? ParseOnOff(string? value) => value switch {
        "1" or "true" or "on" => true,
        "0" or "false" or "off" => false,
        _ => null
    };
}
