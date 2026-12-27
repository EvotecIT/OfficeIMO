using System.Globalization;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    // Cells on the edge of a merged area that receive its outline. A longer edge would create cells without content.
    private const int MaximumMergedOutlineCells = 4096;

    /// <summary>The outline, diagonals, rotation, indent and shrinking that one cell style gives its cells.</summary>
    private sealed class OdsCellEdges {
        internal static readonly string[] Outline = { "left", "right", "top", "bottom" };
        internal Dictionary<string, (string Style, OfficeColor Color)> Sides { get; } = new(StringComparer.Ordinal);
        internal (string Style, OfficeColor Color)? Diagonal { get; set; }
        internal bool DiagonalUp { get; set; }
        internal bool DiagonalDown { get; set; }
        internal int? Rotation { get; set; }
        internal uint Indent { get; set; }
        internal bool Shrinks { get; set; }
        internal bool Approximated { get; set; }
        internal bool HasAlignment => Rotation.HasValue || Indent > 0 || Shrinks;
        internal bool IsEmpty => Sides.Count == 0 && Diagonal == null && !HasAlignment;
    }

    private static OdsCellEdges ReadCellEdges(OdsDocument source, string? styleName) {
        var edges = new OdsCellEdges();
        List<OdfStyle> chain = (styleName != null && source.Styles.Find(OdfStyleFamily.TableCell, styleName) is { } style
            ? source.Styles.Resolve(style) : Enumerable.Empty<OdfStyle>()).ToList();
        if (source.Styles.FindDefault(OdfStyleFamily.TableCell) is { } familyDefault) chain.Add(familyDefault);
        List<XElement> cells = chain.Select(static item => item.Element.Element(OdfNamespaces.Style + "table-cell-properties"))
            .Where(static item => item != null).ToList()!;
        string? Read(XName name) => cells.Select(item => (string?)item.Attribute(name)).FirstOrDefault(static value => value != null);

        foreach (string side in OdsCellEdges.Outline) {
            // The nearest style that states the side, or all sides at once, decides.
            string? border = cells.Select(item => (string?)item.Attribute(OdfNamespaces.Fo + "border-" + side) ?? (string?)item.Attribute(OdfNamespaces.Fo + "border"))
                .FirstOrDefault(static value => value != null);
            if (ToExcelBorder(border, edges) is { } line) edges.Sides[side] = line;
        }
        foreach ((string name, bool up) in new[] { ("diagonal-bl-tr", true), ("diagonal-tl-br", false) }) {
            if (ToExcelBorder(Read(OdfNamespaces.Style + name), edges) is not { } line) continue;
            // Excel has one line style for both diagonals.
            if (edges.Diagonal is { } other && other != line) edges.Approximated = true;
            else edges.Diagonal = line;
            if (up) edges.DiagonalUp = true; else edges.DiagonalDown = true;
        }

        if (Read(OdfNamespaces.Style + "direction") == "ttb") {
            // Upright letters are stacked. Otherwise Latin text lies on its side and reads downwards.
            edges.Rotation = Read(OdfNamespaces.Style + "glyph-orientation-vertical") == "auto" ? 180 : 255;
        } else if (ReadDegrees(Read(OdfNamespaces.Style + "rotation-angle")) is { } degrees) {
            int turned = (int)Math.Round(((degrees % 360D) + 360D) % 360D) % 360;
            // Excel turns text by up to 90 degrees each way. Beyond that the text would stand on its head.
            if (turned is > 0 and <= 90) edges.Rotation = turned;
            else if (turned >= 270) edges.Rotation = 90 + 360 - turned;
            else if (turned != 0) edges.Approximated = true;
        }
        edges.Shrinks = OdfBoolean.ReadCompatible(Read(OdfNamespaces.Style + "shrink-to-fit"), false);
        // An indent is a paragraph margin, which counts for text at the left or right of the cell only.
        string? margin = chain.Select(static item => (string?)item.Element.Element(OdfNamespaces.Style + "paragraph-properties")?.Attribute(OdfNamespaces.Fo + "margin-left"))
            .FirstOrDefault(static value => value != null);
        string? align = chain.Select(static item => item.TextAlign).FirstOrDefault(static value => value != null);
        if (align is "start" or "left" or "end" or "right" && OdfLength.ReadPoints(margin) is double points && points > 0D)
            edges.Indent = (uint)Math.Min(250D, Math.Max(1D, Math.Round(points / ExcelIndentPoints)));
        return edges;
    }

    private static double? ReadDegrees(string? value) {
        if (value == null) return null;
        value = value.Trim();
        double scale = 1D;
        foreach ((string unit, double factor) in new[] { ("grad", 0.9D), ("rad", 180D / Math.PI), ("deg", 1D) }) {
            if (!value.EndsWith(unit, StringComparison.Ordinal)) continue;
            (value, scale) = (value.Substring(0, value.Length - unit.Length), factor);
            break;
        }
        return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double angle) && Math.Abs(angle) <= 1E6D ? angle * scale : null;
    }

    // One indent step is as wide as three spaces of the usual 10 point font.
    private const double ExcelIndentPoints = 8.34D;

    private static (string Style, OfficeColor Color)? ToExcelBorder(string? value, OdsCellEdges edges) {
        if (OdfBorder.Parse(value) is not { } side) {
            if (!string.IsNullOrWhiteSpace(value)) edges.Approximated = true;
            return null;
        }
        if (side.Width.ToPoints() <= 0D || side.Color.A == 0) return null;
        double width = side.Width.ToPoints();
        ExcelBorderStyle style = side.LineKind == OfficeBorderLineKind.Double ? ExcelBorderStyle.Double : side.DashStyle switch {
            OfficeStrokeDashStyle.Dash => width < 1.25D ? ExcelBorderStyle.Dashed : ExcelBorderStyle.MediumDashed,
            OfficeStrokeDashStyle.Dot => ExcelBorderStyle.Dotted,
            OfficeStrokeDashStyle.DashDot => width < 1.25D ? ExcelBorderStyle.DashDot : ExcelBorderStyle.MediumDashDot,
            OfficeStrokeDashStyle.DashDotDot => width < 1.25D ? ExcelBorderStyle.DashDotDot : ExcelBorderStyle.MediumDashDotDot,
            _ => width < 1.25D ? ExcelBorderStyle.Thin : width < 2.25D ? ExcelBorderStyle.Medium : ExcelBorderStyle.Thick
        };
        return (style.ToOpenXmlToken(), side.Color);
    }

    /// <summary>Gives a cell the chosen sides of the outline and, for the cell itself, its diagonals and text direction.</summary>
    private static void ApplyCellEdges(ExcelSheet sheet, int row, int column, string styleName, OdsCellEdges edges, bool left, bool right, bool top, bool bottom,
        bool own, Dictionary<(uint BaseStyle, string Key), uint> cache) {
        string key = styleName + (char)('0' + (left ? 1 : 0) + (right ? 2 : 0) + (top ? 4 : 0) + (bottom ? 8 : 0) + (own ? 16 : 0));
        sheet.CellDerivedStyle(row, column, key, cache, (styles, baseStyle, theme) => {
            uint result = baseStyle;
            bool draws = own && edges.Diagonal != null || edges.Sides.Any(side => IsChosen(side.Key));
            if (draws) result = styles.DeriveBorder(result, border => {
                foreach (string side in OdsCellEdges.Outline)
                    if (IsChosen(side) && edges.Sides.TryGetValue(side, out (string Style, OfficeColor Color) line))
                        ExcelStylesheet.SetBorderSide(border, side, line.Style, ExcelStyleColor.From(line.Color, theme));
                if (!own || edges.Diagonal is not { } diagonal) return;
                ExcelStylesheet.SetBorderSide(border, "diagonal", diagonal.Style, ExcelStyleColor.From(diagonal.Color, theme));
                border.SetBooleanAttribute("diagonalUp", edges.DiagonalUp ? true : null);
                border.SetBooleanAttribute("diagonalDown", edges.DiagonalDown ? true : null);
            });
            if (own && edges.HasAlignment) result = styles.DeriveAlignment(result, alignment => {
                if (edges.Rotation is int rotation) alignment.SetInt32Attribute("textRotation", rotation);
                if (edges.Indent > 0) ExcelStylesheet.SetIndent(alignment, edges.Indent);
                if (edges.Shrinks) alignment.SetBooleanAttribute("shrinkToFit", true);
            });
            return result;
        });

        bool IsChosen(string side) => side switch { "left" => left, "right" => right, "top" => top, _ => bottom };
    }

    /// <summary>
    /// Draws the outline of a merged area on the cells along its edges, as Excel keeps it. These cells count against
    /// <paramref name="available"/>. The result is how many there are, or null when they do not fit.
    /// </summary>
    private static int? ApplyMergedEdges(ExcelSheet sheet, int row, int column, int lastRow, int lastColumn, string styleName, OdsCellEdges edges,
        Dictionary<(uint BaseStyle, string Key), uint> cache, long available) {
        if (edges.Sides.Count == 0) return 0;
        long rows = lastRow - row + 1L, columns = lastColumn - column + 1L;
        // The first cell of the area is there already.
        long cells = (rows == 1 || columns == 1 ? rows * columns : 2L * (rows + columns) - 4L) - 1L;
        if (cells > Math.Min(MaximumMergedOutlineCells, available)) return null;
        for (int y = row; y <= lastRow; y++)
            for (int x = column; x <= lastColumn; x = x < lastColumn && y > row && y < lastRow ? lastColumn : x + 1)
                if (y != row || x != column)
                    ApplyCellEdges(sheet, y, x, styleName, edges, x == column, x == lastColumn, y == row, y == lastRow, own: false, cache);
        return (int)cells;
    }

    /// <summary>Reads the differently formatted parts of a text cell, or null when the text has one format.</summary>
    private static List<ExcelRichTextRun>? ReadCellTextRuns(OdsDocument source, OdsCellRun cell) {
        if (cell.Value.Kind != OdsCellValueKind.String || cell.Formula != null) return null;
        // Text parts would turn an error value into a text.
        if (cell.IsMarkedAsError && TryGetExcelError(cell.Value, out _)) return null;
        List<XElement> paragraphs = cell.Element.Elements(OdfNamespaces.Text + "p").ToList();
        if (!paragraphs.Any(static paragraph => paragraph.Descendants(OdfNamespaces.Text + "span").Any(static span => span.Attribute(OdfNamespaces.Text + "style-name") != null)))
            return null;
        var runs = new List<ExcelRichTextRun>();
        // The text of the last run, which grows with every part that has the same format.
        var last = new StringBuilder();
        bool styled = false;
        int remaining = OdfTextCodec.MaximumDecodedCharacters;
        foreach (XElement paragraph in paragraphs) {
            if (paragraph != paragraphs[0]) Append("\n", paragraph);
            OdfTextCodec.TextSnapshot decoded = OdfTextCodec.Snapshot(paragraph);
            foreach ((XElement owner, XNode node) in EnumerateTextNodes(paragraph)) {
                string text = decoded.ReadNodes(new[] { node }, ref remaining);
                if (text.Length > 0) Append(text, owner);
            }
        }
        if (runs.Count > 0) runs[runs.Count - 1].Text = last.ToString();
        return styled && string.Concat(runs.Select(static run => run.Text)) == cell.Value.LexicalValue ? runs : null;

        void Append(string text, XElement owner) {
            List<OdfStyle> spans = OdfInlineStyleResolver.InlineStyles(source.Styles, owner, "content.xml").ToList();
            styled |= spans.Any(static style => style.TextProperties?.HasAttributes == true);
            ExcelRichTextRun run = CreateTextRun(text, spans, cell);
            if (runs.Count == 0 || !HasSameFormat(runs[runs.Count - 1], run)) {
                if (runs.Count > 0) runs[runs.Count - 1].Text = last.ToString();
                last.Clear();
                runs.Add(run);
            }
            last.Append(text);
        }

        static bool HasSameFormat(ExcelRichTextRun first, ExcelRichTextRun second) =>
            (first.Bold, first.Italic, first.UnderlineStyle, first.Strikethrough, first.Baseline, first.Color, first.FontFamily, first.FontSize) ==
            (second.Bold, second.Italic, second.UnderlineStyle, second.Strikethrough, second.Baseline, second.Color, second.FontFamily, second.FontSize);
    }
}
