using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Word;

public sealed partial class WordPaperStyle {
    /// <summary>Fits relative column widths within the current table/container width while reserving room for each header's longest word and horizontal padding.</summary>
    /// <param name="table">A populated table with one unmerged header cell per column. Apply header typography before sizing.</param>
    /// <param name="relativeWidths">Non-negative column weights; omitted weights give equal desired widths. The values need not sum to 100.</param>
    /// <remarks>
    /// Words break at whitespace, not hyphens, so compound labels remain intact. Measurements use
    /// OfficeIMO.Core estimates, bounded below by managed TrueType and standard fallback advances. The resulting
    /// fixed grid and cell widths are in twips. Reapply after changing header text, typography or page geometry.
    /// </remarks>
    /// <exception cref="InvalidOperationException">The header minima exceed the available width, or the table has merged or irregular rows.</exception>
    public void FitTableColumnsToHeaders(WordTable table, params int[] relativeWidths) {
        ArgumentNullException.ThrowIfNull(table);
        ArgumentNullException.ThrowIfNull(relativeWidths);
        IReadOnlyList<WordTableRow> rows = table.Rows;
        int count = rows.Count == 0 ? 0 : rows[0].Cells.Count;
        if (count == 0) throw new InvalidOperationException("Header-aware sizing requires a populated header row.");
        if (rows.Any(row => row.Cells.Count != count || row.Cells.Any(cell =>
                cell.PropertiesNode().WChild("gridSpan").Exists || cell.HasVerticalMerge || cell.HasHorizontalMerge))) {
            throw new InvalidOperationException("Header-aware sizing requires rectangular, unmerged table rows.");
        }
        int[] weights = relativeWidths.Length == 0 ? Enumerable.Repeat(1, count).ToArray() : relativeWidths;
        if (weights.Length != count) throw new ArgumentException($"Expected {count} column weights.", nameof(relativeWidths));
        if (weights.Any(weight => weight < 0) || weights.All(weight => weight == 0)) {
            throw new ArgumentException("Column weights must be non-negative with at least one positive weight.", nameof(relativeWidths));
        }

        int available = Math.Min(table.EstimateTableWidthInDxa(), table.EstimateAvailableContainerWidthInDxa());
        var measurer = OfficeTextMeasurer.Create();
        OfficeXmlNode styles = WordPackageView.For(table.Document).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default;
        var authoredStyles = new HeaderTextStyles(styles);
        int[] minima = rows[0].Cells.Select(cell => MeasureHeaderMinimum(cell, table, measurer, authoredStyles)).ToArray();
        long required = minima.Sum(width => (long)width);
        if (required > available) {
            throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture,
                "Header words and horizontal padding require {0:0.##} pt, but the table has only {1:0.##} pt available. Widen the page/table, reduce header typography or padding, or shorten the headers.",
                required / 20D, available / 20D));
        }
        int[] widths = AllocateHeaderWidths(available, minima, weights);
        // Keep the serialized preferred width, fixed layout, grid and every row in agreement.
        table.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus((long)available * 635));
        table.ColumnWidths = widths.Select(width => (WordTableWidth?)WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus((long)width * 635))).ToList();
        WordXmlEdits.ReplaceChild(table.PropertiesNode(), "tblLayout", WTblPrView.Order).SetAttribute(W, "type", "fixed");
        table.RefreshGrid();
    }

    private int MeasureHeaderMinimum(WordTableCell cell, WordTable table, OfficeTextMeasurer measurer, HeaderTextStyles styles) {
        double longest = 0D;
        foreach (OfficeXmlNode paragraph in cell.Node().WElements("p")) {
            double wordWidth = 0D;
            foreach (OfficeXmlNode run in WordFieldInventory.EnumerateFieldContent(paragraph).Where(element => element.Is(W, "r"))) {
                OfficeXmlNode direct = run.WChild("rPr");
                OfficeXmlNode[] inherited = styles.RunProperties(direct.WChild("rStyle").WVal(), paragraph.WChild("pPr").WChild("pStyle").WVal()).ToArray();
                string family = direct.WChild("rFonts").WAttr("ascii") ?? inherited.Select(style => style.WChild("rFonts").WAttr("ascii"))
                    .FirstOrDefault(value => !string.IsNullOrEmpty(value)) ?? FontFamily;
                double size = int.TryParse(direct.WChild("sz").WVal(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int sizeInHalfPoints)
                    ? sizeInHalfPoints / 2D
                    : inherited.Select(style => style.WChild("sz").WVal())
                        .Select(value => OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, NumberStyles.Number, CultureInfo.InvariantCulture, out double halfPoints)
                            ? (double?)(halfPoints / 2D) : null).FirstOrDefault(value => value.HasValue) ?? 9D;
                bool bold = ReadEmphasis("b");
                bool italic = ReadEmphasis("i");
                bool ReadEmphasis(string name) => direct.WChild(name).OnOff()
                    ?? inherited.Select(style => style.WChild(name).OnOff()).FirstOrDefault(value => value.HasValue) ?? false;
                var font = new OfficeFontInfo(family, size, (bold ? OfficeFontStyle.Bold : 0) | (italic ? OfficeFontStyle.Italic : 0));
                OfficeTextMeasurementStyle measurement = measurer.CreateStyle(font, 72D);
                OfficeTrueTypeFont? metrics = OfficeTrueTypeFont.LoadFontFamilyForTextOrNull(family, font.Face, run.InnerText, out _);
                foreach (OfficeXmlNode content in run.Children()) {
                    if (content.Is(W, "br") || content.Is(W, "tab")) {
                        longest = Math.Max(longest, wordWidth);
                        wordWidth = 0D;
                    } else if (content.Is(W, "t")) {
                        var segment = new System.Text.StringBuilder();
                        foreach (char character in content.InnerText) {
                            if (char.IsWhiteSpace(character) && character != '\u00a0' && character != '\u202f') {
                                wordWidth += MeasureSegment(segment.ToString());
                                segment.Clear();
                                longest = Math.Max(longest, wordWidth);
                                wordWidth = 0D;
                            } else {
                                segment.Append(character);
                            }
                        }
                        wordWidth += MeasureSegment(segment.ToString());
                    }
                }
                double MeasureSegment(string text) => Math.Max(
                    OfficeStandardFontMetrics.MeasureFallbackWidth(text, size, font.Style),
                    Math.Max(measurer.MeasureWidth(text, measurement), metrics?.Measure(text, size) ?? 0D));
            }
            longest = Math.Max(longest, wordWidth);
        }
        int left = checked((int)(cell.PaddingLeft ?? table.StyleDetails?.MarginDefaultLeft ?? TableCellHorizontalPadding).ToTwips());
        int right = checked((int)(cell.PaddingRight ?? table.StyleDetails?.MarginDefaultRight ?? TableCellHorizontalPadding).ToTwips());
        // Round strictly outward: an exact twip boundary must survive PDF grid normalization.
        return Math.Max(1, checked((int)Math.Floor(longest * 20D) + 1 + Math.Max(0, left) + Math.Max(0, right)));
    }

    private sealed class HeaderTextStyles {
        private readonly Dictionary<string, OfficeXmlNode> _styleById = new(StringComparer.Ordinal);
        private readonly Dictionary<string, string> _defaultByType = new(StringComparer.Ordinal);

        internal HeaderTextStyles(OfficeXmlNode styles) {
            foreach (OfficeXmlNode style in styles.WElements("style")) {
                if (style.WAttr("styleId") is not { } id) continue;
                if (!_styleById.ContainsKey(id)) _styleById.Add(id, style);
                if (style.WAttr("type") is { } type && !_defaultByType.ContainsKey(type) &&
                    style.WAttr("default") is "true" or "1" or "on") {
                    _defaultByType.Add(type, id);
                }
            }
        }

        internal IEnumerable<OfficeXmlNode> RunProperties(string? character, string? paragraph) {
            foreach (OfficeXmlNode run in StyleRunProperties(character, "character")) yield return run;
            foreach (OfficeXmlNode run in StyleRunProperties(paragraph, "paragraph")) yield return run;
        }

        private IEnumerable<OfficeXmlNode> StyleRunProperties(string? id, string type) {
            if (string.IsNullOrWhiteSpace(id)) _defaultByType.TryGetValue(type, out id);
            var visited = new HashSet<string>(StringComparer.Ordinal);
            while (id != null && visited.Add(id) && _styleById.TryGetValue(id, out OfficeXmlNode style)) {
                string? actualType = style.WAttr("type");
                if (actualType != null && actualType != type) yield break;
                OfficeXmlNode properties = style.WChild("rPr");
                if (properties.Exists) yield return properties;
                id = style.WChild("basedOn").WVal();
            }
        }
    }

    // Clamp undersized columns, then redistribute the remaining width in the requested ratio.
    private static int[] AllocateHeaderWidths(int available, int[] minima, int[] weights) {
        var widths = new int[minima.Length];
        var pending = new HashSet<int>(Enumerable.Range(0, minima.Length));
        int remaining = available;
        while (pending.Count > 0) {
            double totalWeight = pending.Sum(index => (double)weights[index]);
            int[] clamped = pending.Where(index => (totalWeight == 0D ? remaining / (double)pending.Count
                : remaining * (double)weights[index] / totalWeight) < minima[index]).ToArray();
            if (clamped.Length == 0) {
                int[] indices = pending.OrderBy(index => index).ToArray();
                int assigned = 0;
                foreach (int index in indices) {
                    widths[index] = (int)Math.Floor(totalWeight == 0D ? remaining / (double)indices.Length
                        : remaining * (double)weights[index] / totalWeight);
                    assigned += widths[index];
                }
                for (int index = 0; index < remaining - assigned; index++) widths[indices[index % indices.Length]]++;
                break;
            }
            foreach (int index in clamped) {
                widths[index] = minima[index];
                remaining -= minima[index];
                pending.Remove(index);
            }
        }
        return widths;
    }
}
