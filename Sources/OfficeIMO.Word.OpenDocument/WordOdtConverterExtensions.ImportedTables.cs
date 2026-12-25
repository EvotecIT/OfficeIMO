using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    /// <summary>Gives a Word table the sizes, borders, fills and margins of an ODT table, before its cells are merged.</summary>
    /// <returns>The width of each column in points, or null when Word lays the table out.</returns>
    private static double[]? ApplyTableLayout(OdtTable source, IReadOnlyList<OdtTableRow> sourceRows, WordTable target, int columns, double available, OdtImportContext context) {
        const int W = WordXml.W;
        XNamespace fo = OdfNamespaces.Fo, style = OdfNamespaces.Style, table = OdfNamespaces.Table;
        OdtStyleReader styles = context.Styles;
        // A table without any style keeps Word's plain grid, which is easier to read than no lines at all.
        bool styled = source.Element.Attribute(table + "style-name") != null ||
            sourceRows.SelectMany(row => row.Cells).Any(cell => cell.Element.Attribute(table + "style-name") != null);
        if (!styled) return null;
        target.Style = WordTableStyle.TableNormal;
        OfficeXmlNode properties = target.Node().GetOrPrependChild(W, "tblPr");

        double left = ReadPoints(Table(fo + "margin-left")) ?? 0D, right = ReadPoints(Table(fo + "margin-right")) ?? 0D;
        string? align = Table(table + "align"), relative = Table(style + "rel-width");
        double? width = ReadPoints(Table(style + "width"));
        bool fills = align is null or "margins";
        double total = fills || width is null or <= 0D ? Math.Max(36D, available - left - right) : width.Value;
        double[] widths = ReadColumnWidths(source.Element, columns, total, context, out bool stated);
        if (stated || width > 0D) {
            if (!fills && width is null) total = widths.Sum();
            else {
                double factor = total / widths.Sum();
                for (int column = 0; column < columns; column++) widths[column] *= factor;
            }
            OfficeXmlNode grid = target.Node().Child(W, "tblGrid");
            List<OfficeXmlNode> gridColumns = grid.Children(W, "gridCol").ToList();
            for (int column = 0; column < columns && column < gridColumns.Count; column++) gridColumns[column].SetAttribute(W, "w", Twips(widths[column]));
            bool percent = relative?.EndsWith("%", StringComparison.Ordinal) == true &&
                double.TryParse(relative.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out double share) && share is > 0D and <= 200D;
            OfficeXmlNode size = WordXmlEdits.ReplaceChild(properties, "tblW", WTblPrView.Order);
            size.SetAttribute(W, "w", percent ? Math.Round(double.Parse(relative!.TrimEnd('%'), CultureInfo.InvariantCulture) * 50D).ToString(CultureInfo.InvariantCulture) : Twips(total));
            size.SetAttribute(W, "type", percent ? "pct" : "dxa");
            WordXmlEdits.ReplaceChild(properties, "tblLayout", WTblPrView.Order).SetAttribute(W, "type", "fixed");
        }
        if (align is "center" or "right") WordXmlEdits.ReplaceChild(properties, "jc", WTblPrView.Order, align);
        else if (left != 0D) {
            OfficeXmlNode indent = WordXmlEdits.ReplaceChild(properties, "tblInd", WTblPrView.Order);
            indent.SetAttribute(W, "w", Twips(left));
            indent.SetAttribute(W, "type", "dxa");
        }
        if (Table(style + "writing-mode") is "rl-tb" or "rl") WordXmlEdits.ReplaceChild(properties, "bidiVisual", WTblPrView.Order);
        if ((string?)source.Element.Element(table + "desc") is { Length: > 0 } description) target.Description = description;

        string? tableFill = Table(fo + "background-color");
        IReadOnlyList<WordTableRow> rows = target.Rows;
        bool heading = true;
        for (int row = 0; row < sourceRows.Count && row < rows.Count; row++) {
            XElement element = sourceRows[row].Element;
            OfficeXmlNode rowNode = rows[row].RowNode;
            double? exact = ReadPoints(styles.Read(element, OdfStyleFamily.TableRow, style + "row-height"));
            double? height = exact ?? ReadPoints(styles.Read(element, OdfStyleFamily.TableRow, style + "min-row-height"));
            heading &= element.Parent?.Name == table + "table-header-rows";
            bool whole = styles.Read(element, OdfStyleFamily.TableRow, fo + "keep-together") == "always";
            if (height > 0D) rows[row].MinimumHeight = OfficeLength.Points(height.Value);
            if (height > 0D && exact > 0D) rowNode.WChild("trPr").WChild("trHeight").SetAttribute(W, "hRule", "exact");
            if (heading && row < sourceRows.Count - 1) rows[row].RepeatHeaderRow = true;
            if (whole) rows[row].AllowRowBreakAcrossPages = false;
            string? rowFill = styles.Read(element, OdfStyleFamily.TableRow, fo + "background-color");

            IReadOnlyList<OdtTableCell> cells = sourceRows[row].Cells;
            for (int column = 0; column < cells.Count && column < columns; column++) {
                if (cells[column].IsCovered) continue;
                int span = Math.Max(1, Math.Min(cells[column].ColumnSpan, columns - column));
                // Word draws a cell that spans rows piece by piece.
                int pieces = Math.Max(1, Math.Min(cells[column].RowSpan, rows.Count - row));
                for (int piece = 0; piece < pieces; piece++)
                    ApplyCellLayout(cells[column].Element, rows[row + piece].Cells[column], rowFill ?? tableFill,
                        stated || width > 0D ? widths.Skip(column).Take(span).Sum() : null, piece > 0, piece < pieces - 1, context);
            }
        }
        return widths;

        string? Table(XName name) => styles.Read(source.Element, OdfStyleFamily.Table, name);
    }

    private static void ApplyCellLayout(XElement source, WordTableCell target, string? fallbackFill, double? width, bool openTop, bool openBottom, OdtImportContext context) {
        const int W = WordXml.W;
        XNamespace fo = OdfNamespaces.Fo;
        OfficeXmlNode properties = target.CellNode.GetOrPrependChild(W, "tcPr");
        if (width is { } points) {
            OfficeXmlNode size = WordXmlEdits.ReplaceChild(properties, "tcW", WTcPrView.Order);
            size.SetAttribute(W, "w", Twips(points));
            size.SetAttribute(W, "type", "dxa");
        }
        OfficeXmlNode borders = default, margins = default;
        // Both lists follow the order that the schema asks for.
        foreach (string side in new[] { "top", "left", "bottom", "right" }) {
            bool inside = side == "top" && openTop || side == "bottom" && openBottom;
            if (!inside && OdfBorder.Parse(Read(fo + ("border-" + side), fo + "border")) is { } border && border.Width.ToPoints() > 0D) {
                if (borders.IsNone) borders = WordXmlEdits.ReplaceChild(properties, "tcBorders", WTcPrView.Order);
                WriteWordBorder(borders.Append(borders.CreateElement(W, side)), border, 0D);
            }
            double padding = ReadPoints(Read(fo + ("padding-" + side), fo + "padding")) ?? 0D;
            // Word's own cells have 5.4 points at the sides and nothing above and below.
            if (Math.Abs(padding - (side is "left" or "right" ? 5.4D : 0D)) < 0.05D || padding < 0D) continue;
            if (margins.IsNone) margins = WordXmlEdits.ReplaceChild(properties, "tcMar", WTcPrView.Order);
            OfficeXmlNode margin = margins.Append(margins.CreateElement(W, side));
            margin.SetAttribute(W, "w", Twips(padding));
            margin.SetAttribute(W, "type", "dxa");
        }
        if (OdfColor.TryParse(Read(fo + "background-color") ?? fallbackFill, out OdfColor fill)) target.FillColor = (OfficeColor)fill;
        string? position = Read(OdfNamespaces.Style + "vertical-align");
        if (position is "middle" or "bottom") WordXmlEdits.ReplaceChild(properties, "vAlign", WTcPrView.Order, position == "middle" ? "center" : "bottom");

        string? Read(params XName[] names) => context.Styles.Read(source, OdfStyleFamily.TableCell, names);
    }

    private static void WriteWordBorder(OfficeXmlNode target, OfficeBorderSide border, double space) {
        bool twice = border.LineKind == OfficeBorderLineKind.Double;
        target.SetAttribute(WordXml.W, "val", twice ? "double" : border.DashStyle == OfficeStrokeDashStyle.Solid ? "single" :
            border.DashStyle == OfficeStrokeDashStyle.Dot ? "dotted" : "dashed");
        target.SetAttribute(WordXml.W, "sz", Math.Max(2, Math.Min(96, (int)Math.Round(border.Width.ToPoints() * 8D))).ToString(CultureInfo.InvariantCulture));
        target.SetAttribute(WordXml.W, "space", Math.Max(0, Math.Min(31, (int)Math.Round(space))).ToString(CultureInfo.InvariantCulture));
        target.SetAttribute(WordXml.W, "color", OfficeColor.FromRgb(border.Color.R, border.Color.G, border.Color.B).ToRgbHex());
    }

    /// <summary>The columns' widths in points. Columns that state none share what the others leave.</summary>
    private static double[] ReadColumnWidths(XElement source, int columns, double total, OdtImportContext context, out bool stated) {
        XNamespace style = OdfNamespaces.Style, table = OdfNamespaces.Table;
        var widths = new double[columns];
        var shares = new double[columns];
        int next = 0;
        foreach (XElement column in Columns(source)) {
            double width = ReadPoints(context.Styles.Read(column, OdfStyleFamily.TableColumn, style + "column-width")) ?? 0D;
            string? relative = context.Styles.Read(column, OdfStyleFamily.TableColumn, style + "rel-column-width");
            double share = relative != null && double.TryParse(relative.TrimEnd('*'), NumberStyles.Float, CultureInfo.InvariantCulture, out double part) && part > 0D ? part : 0D;
            long repeated = OdsRepeatModel.Read(column, table + "number-columns-repeated");
            for (long copy = 0; copy < repeated && next < columns; copy++, next++) {
                widths[next] = Math.Max(0D, width);
                shares[next] = share;
            }
            if (next == columns) break;
        }
        stated = widths.Any(width => width > 0D);
        if (!stated && shares.All(share => share > 0D)) {
            stated = true;
            return shares.Select(share => total * share / shares.Sum()).ToArray();
        }
        int open = widths.Count(width => width <= 0D);
        if (open > 0) {
            double rest = Math.Max(total - widths.Sum(), 0D), each = rest >= 6D * open ? rest / open : total / columns;
            for (int column = 0; column < columns; column++) if (widths[column] <= 0D) widths[column] = each;
        }
        return widths;

        static IEnumerable<XElement> Columns(XElement container) => container.Elements().SelectMany(item =>
            item.Name == OdfNamespaces.Table + "table-column" ? new[] { item } :
            item.Name.Namespace == OdfNamespaces.Table && item.Name.LocalName is "table-columns" or "table-header-columns" or "table-column-group" ? Columns(item) : Array.Empty<XElement>());
    }
}
