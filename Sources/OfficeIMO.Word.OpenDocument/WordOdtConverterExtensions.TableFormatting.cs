using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>What every step of one conversion to ODT works with.</summary>
    private sealed class OdtExportContext {
        private readonly Dictionary<string, string> _sharedStyles = new(StringComparer.Ordinal);

        internal OdtExportContext(WordDocument source, OdtDocument target, WordOdtExportOptions options, OfficeLength textWidth) {
            Source = source;
            Target = target;
            Options = options;
            TextWidth = textWidth;
            Styles = new OdtStyleWriter(source, target);
        }

        internal WordDocument Source { get; }
        internal OdtDocument Target { get; }
        internal WordOdtExportOptions Options { get; }
        internal OdfImageValidationBudget ImageBudget { get; } = new();
        internal OdtStyleWriter Styles { get; }
        /// <summary>The width between the page margins.</summary>
        internal OfficeLength TextWidth { get; }

        internal int Charts, SkippedCharts, Comments, MixedFieldResults;
        private Dictionary<string, WordComment>? _comments;

        internal WordComment? FindComment(string? id) {
            if (_comments == null) {
                _comments = new Dictionary<string, WordComment>(StringComparer.Ordinal);
                foreach (WordComment comment in Source.Comments) if (comment.Id is { } key && !_comments.ContainsKey(key)) _comments.Add(key, comment);
            }
            return id != null && _comments.TryGetValue(id, out WordComment? found) ? found : null;
        }

        /// <summary>Gives an element an automatic style, one for all elements that look the same.</summary>
        internal void SetStyle(XElement element, OdfStyleFamily family, string prefix, params XAttribute?[] properties) {
            XAttribute[] stated = properties.Where(attribute => attribute != null).Select(attribute => attribute!).ToArray();
            if (stated.Length == 0) return;
            string part = Target.GetPartPath(element);
            XName owner = (family == OdfStyleFamily.Graphic ? OdfNamespaces.Draw : OdfNamespaces.Table) + "style-name";
            string key = part + "|" + family + "|" + string.Join("|", stated.Select(attribute => attribute.Name + "=" + attribute.Value));
            if (!_sharedStyles.TryGetValue(key, out string? name)) {
                OdfStyle style = Target.Styles.CreateAutomaticIn(part, family, prefix, null);
                style.Element.Add(new XElement(OdfNamespaces.Style + (OdfStyleRepository.FamilyToken(family) + "-properties"), stated));
                _sharedStyles.Add(key, name = style.Name);
            }
            element.SetAttributeValue(owner, name);
        }
    }

    private static readonly WordTableBorderSide[] CellSides =
        { WordTableBorderSide.Left, WordTableBorderSide.Top, WordTableBorderSide.Right, WordTableBorderSide.Bottom };

    /// <summary>
    /// Writes the size, position and heading rows of a table that can take an available width in points. Returns the
    /// width of each column in points, or 0 where Word leaves it open. The cells follow one by one.
    /// </summary>
    private static double[] WriteTableLayout(WordTableInfo source, OdtTable target, int columns, double available, OdtExportContext context) {
        XNamespace fo = OdfNamespaces.Fo, style = OdfNamespaces.Style, table = OdfNamespaces.Table;
        WordTable word = source.Source!;
        OfficeXmlNode properties = word.Node().WChild("tblPr");
        double[] widths = ReadColumnWidths(source, columns);
        (double? preferred, double? percent) = ReadWidth(properties.WChild("tblW"), available);
        double total = preferred ?? widths.Sum();
        if (total > 0D) {
            double known = widths.Sum();
            int open = widths.Count(width => width <= 0D);
            // Columns without a width share what the others leave.
            double share = open == 0 ? 0D : Math.Max(total - known, 0D) is var rest && rest >= 6D * open ? rest / open : (known > 0D ? known / (columns - open) : total / columns);
            for (int column = 0; column < columns; column++) if (widths[column] <= 0D) widths[column] = share;
            if (preferred.HasValue) {
                double factor = total / widths.Sum();
                for (int column = 0; column < columns; column++) widths[column] *= factor;
            } else total = widths.Sum();
            XElement[] definitions = widths.Select(_ => new XElement(table + "table-column")).ToArray();
            XElement[] replaced = target.Element.Elements(table + "table-column").ToArray();
            replaced[0].AddBeforeSelf(definitions);
            foreach (XElement column in replaced) column.Remove();
            for (int column = 0; column < columns; column++)
                context.SetStyle(definitions[column], OdfStyleFamily.TableColumn, "ofTableColumn", new XAttribute(style + "column-width", Points(widths[column])));
        }

        string align = properties.WChild("jc").WVal() switch { "center" => "center", "right" or "end" => "right", _ => "left" };
        OfficeXmlNode fill = WordRunFormatting.ResolveTableShading(word);
        context.SetStyle(target.Element, OdfStyleFamily.Table, "ofTable",
            total > 0D ? new XAttribute(style + "width", Points(total)) : null,
            percent.HasValue ? new XAttribute(style + "rel-width", Math.Round(percent.Value).ToString(CultureInfo.InvariantCulture) + "%") : null,
            new XAttribute(table + "align", align),
            align == "left" && ReadWidth(properties.WChild("tblInd"), available).Points is double indent && indent != 0D ? new XAttribute(fo + "margin-left", Points(indent)) : null,
            new XAttribute(table + "border-model", "collapsing"),
            properties.WChild("bidiVisual").OnOff() == true ? new XAttribute(style + "writing-mode", "rl-tb") : null,
            fill.Exists && context.Styles.FillOf(fill) is var color && color != "transparent" ? new XAttribute(fo + "background-color", color) : null);
        if (!string.IsNullOrWhiteSpace(source.Description)) target.Element.AddFirst(new XElement(table + "desc", source.Description));

        XElement[] rows = target.Element.Elements(table + "table-row").ToArray();
        IReadOnlyList<WordTableRow> sourceRows = word.Rows;
        int headers = 0;
        for (int row = 0; row < sourceRows.Count && row < rows.Length; row++) {
            OfficeXmlNode rowProperties = sourceRows[row].RowNode.WChild("trPr");
            OfficeXmlNode height = rowProperties.WChild("trHeight");
            double points = (height.WInt32("val") ?? 0) / 20D;
            context.SetStyle(rows[row], OdfStyleFamily.TableRow, "ofTableRow",
                points > 0D ? new XAttribute(style + (height.WAttr("hRule") == "exact" ? "row-height" : "min-row-height"), Points(points)) : null,
                rowProperties.WChild("cantSplit").OnOff() == true ? new XAttribute(fo + "keep-together", "always") : null);
            if (headers == row && rowProperties.WChild("tblHeader").OnOff() == true) headers++;
        }
        // Word repeats heading rows only when rows follow them.
        if (headers > 0 && headers < rows.Length) {
            var repeated = new XElement(table + "table-header-rows");
            rows[0].AddBeforeSelf(repeated);
            foreach (XElement row in rows.Take(headers)) {
                row.Remove();
                repeated.Add(row);
            }
        }
        return widths;
    }

    private static void WriteCell(WordTableInfo table, WordTableCellInfo source, OdtTableCell target, OdtExportContext context) {
        if (source.Source is not { } cell) return;
        XNamespace fo = OdfNamespaces.Fo, style = OdfNamespaces.Style;
        var properties = new List<XAttribute?>();
        for (int side = 0; side < CellSides.Length; side++) {
            string name = OdfBorder.Sides[side];
            OfficeXmlNode border = WordRunFormatting.ResolveTableCellBorder(cell, CellSides[side]);
            properties.Add(new XAttribute(fo + ("border-" + name), OdfBorder.Format(ReadBorder(border, context.Source)) ?? "none"));
            properties.Add(new XAttribute(fo + ("padding-" + name), Points(WordRunFormatting.ResolveTableCellMarginTwips(cell, table.Source!, name) / 20D)));
        }
        OfficeXmlNode fill = WordRunFormatting.ResolveTableCellShading(cell);
        if (fill.Exists && context.Styles.FillOf(fill) is var color && color != "transparent") properties.Add(new XAttribute(fo + "background-color", color));
        string? position = cell.Node().WChild("tcPr").WChild("vAlign").WVal();
        if (position is "center" or "bottom") properties.Add(new XAttribute(style + "vertical-align", position == "center" ? "middle" : "bottom"));
        context.SetStyle(target.Element, OdfStyleFamily.TableCell, "ofTableCell", properties.ToArray());
    }

    /// <summary>The columns' widths in points, from the grid or else from the cells; 0 for a column that has none.</summary>
    private static double[] ReadColumnWidths(WordTableInfo source, int columns) {
        var widths = new double[columns];
        IReadOnlyList<OfficeLength> grid = source.Source!.GridColumnWidths;
        if (grid.Count >= columns) {
            for (int column = 0; column < columns; column++) widths[column] = Math.Max(0D, grid[column].ToPoints());
            if (widths.All(width => width > 0D)) return widths;
        }
        foreach (WordTableCellInfo cell in source.Rows.SelectMany(row => row.Cells)) {
            if (cell.ColumnSpan != 1 || cell.LogicalColumnIndex >= columns || widths[(int)cell.LogicalColumnIndex] > 0D || cell.Source == null) continue;
            widths[(int)cell.LogicalColumnIndex] = Math.Max(0D, WordTableWidthNative.AbsoluteCellPoints(cell.Source) ?? 0D);
        }
        return widths;
    }

    private static (double? Points, double? Percent) ReadWidth(OfficeXmlNode width, double available) {
        string? value = width.WAttr("w"), type = width.WAttr("type");
        if (value == null || type is "auto" or "nil") return default;
        bool percentSign = value.EndsWith("%", StringComparison.Ordinal);
        if (!double.TryParse(percentSign ? value.Substring(0, value.Length - 1) : value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) ||
            Math.Abs(number) > 1_000_000D || number == 0D) return default;
        if (!percentSign && type != "pct") return (number / 20D, null);
        double percent = percentSign ? number : number / 50D;
        return percent > 0D ? (available * percent / 100D, percent) : default;
    }

    private static string Points(double points) => OdfLength.Format(OfficeLength.Points(Math.Round(points, 3)))!;
}
