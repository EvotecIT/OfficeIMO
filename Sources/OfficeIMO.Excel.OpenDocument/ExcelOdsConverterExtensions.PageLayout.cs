using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.OpenDocument;

namespace OfficeIMO.Excel.OpenDocument;

public static partial class ExcelOdsConverterExtensions {
    // Two centimeters, which spreadsheet applications use for a page layout without margins.
    private const double UsualPageMarginPoints = 56.69291338582677D;

    /// <summary>Moves the paper, margins, scaling and printed parts of the sheet's master page to the Excel page setup.</summary>
    /// <returns>The number of settings that Excel cannot hold.</returns>
    private static int ApplyOdsPageLayout(OdsDocument source, OdsSheet odsSheet, ExcelSheet sheet, ref int converted) {
        XElement? master = OdfTextOutsideBlocks.FindMasterPage(source, odsSheet.Element);
        string? layoutName = (string?)master?.Attribute(OdfNamespaces.Style + "page-layout-name");
        XElement? layout = layoutName == null ? null : source.GetExistingXml("styles.xml")?.Root?
            .Element(OdfNamespaces.Office + "automatic-styles")?.Elements(OdfNamespaces.Style + "page-layout")
            .FirstOrDefault(element => (string?)element.Attribute(OdfNamespaces.Style + "name") == layoutName);
        XElement? properties = layout?.Element(OdfNamespaces.Style + "page-layout-properties");
        ExcelSheetPageSetup setup = sheet.PageSetup;
        // A file without any page style, as one converted from a workbook without a page setup, leaves the paper to the program that prints it.
        if (master != null) setup.PaperSize = GetUsualPaperSize(source);
        if (properties == null) return 0;

        int unsupported = 0;
        double? width = ReadPagePoints(properties, OdfNamespaces.Fo + "page-width");
        double? height = ReadPagePoints(properties, OdfNamespaces.Fo + "page-height");
        string? orientation = (string?)properties.Attribute(OdfNamespaces.Style + "print-orientation");
        if (orientation is "landscape" or "portrait" || width > 0D && height > 0D) {
            bool landscape = orientation == "landscape" || orientation != "portrait" && width > height;
            setup.Orientation = landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
        }
        if (width > 0D && height > 0D) {
            ExcelPaperSize? paper = FindExcelPaperSize(Math.Min(width.Value, height.Value), Math.Max(width.Value, height.Value));
            if (paper.HasValue) setup.PaperSize = paper.Value;
            else unsupported++;
        }

        double Margin(string side) => Math.Max(0D, ReadPagePoints(properties, OdfNamespaces.Fo + ("margin-" + side))
            ?? ReadPagePoints(properties, OdfNamespaces.Fo + "margin") ?? UsualPageMarginPoints);
        double top = Margin("top"), bottom = Margin("bottom");
        // An ODF page margin ends where the header starts; Excel measures the cells from the edge of the paper.
        setup.SetMargins(OfficeLength.Points(Margin("left")), OfficeLength.Points(Margin("right")),
            OfficeLength.Points(top + ReadHeaderExtent(master!, layout!, "header", "bottom")),
            OfficeLength.Points(bottom + ReadHeaderExtent(master!, layout!, "footer", "top")),
            OfficeLength.Points(top), OfficeLength.Points(bottom));

        uint? pagesWide = ReadPageCount(properties, "scale-to-X"), pagesHigh = ReadPageCount(properties, "scale-to-Y");
        uint? pages = ReadPageCount(properties, "scale-to-pages");
        if (pagesWide > 0U || pagesHigh > 0U) {
            setup.FitToWidth = pagesWide ?? 0U;
            setup.FitToHeight = pagesHigh ?? 0U;
        } else if (pages == 1U) {
            setup.FitToWidth = 1U;
            setup.FitToHeight = 1U;
        } else if (pages > 1U) {
            unsupported++;
        } else if ((string?)properties.Attribute(OdfNamespaces.Style + "scale-to") is { } scale &&
                   double.TryParse(scale.Trim().TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent) &&
                   percent > 0D && Math.Abs(percent - 100D) >= 0.5D) {
            if (percent is >= 10D and <= 400D) setup.Scale = (uint)Math.Round(percent);
            else unsupported++;
        }

        if ((string?)properties.Attribute(OdfNamespaces.Style + "print-page-order") == "ltr") setup.PageOrder = ExcelPageOrder.OverThenDown;
        string? centering = (string?)properties.Attribute(OdfNamespaces.Style + "table-centering");
        if (centering is "horizontal" or "both") setup.HorizontalCentered = true;
        if (centering is "vertical" or "both") setup.VerticalCentered = true;
        string[] printed = ((string?)properties.Attribute(OdfNamespaces.Style + "print") ?? string.Empty)
            .Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        if (printed.Contains("grid")) setup.PrintGridLines = true;
        if (printed.Contains("headers")) setup.PrintHeadings = true;
        converted++;
        return unsupported;
    }

    // Excel keeps this many manual breaks of a sheet.
    private const int MaximumPageBreaks = 1026;

    /// <summary>Moves the rows and columns that repeat on each page, and the page breaks a person set.</summary>
    private static void ApplyOdsPageFlow(OdsDocument source, OdsSheet odsSheet, ExcelSheet sheet, OdsExcelExportOptions options,
        ref int printTitles, ref int pageBreaks, ref int omittedPageBreaks) {
        long omitted = 0;
        (int First, int Last)? titleRows = ReadHeaderExtent(odsSheet.Element, "row", options.MaxRows, out List<int> rowBreaks);
        (int First, int Last)? titleColumns = ReadHeaderExtent(odsSheet.Element, "column", options.MaxColumns, out List<int> columnBreaks);
        if (titleRows.HasValue || titleColumns.HasValue) {
            sheet.PageSetup.SetPrintTitles(titleRows?.First, titleRows?.Last, titleColumns?.First, titleColumns?.Last);
            printTitles++;
        }
        foreach (int row in rowBreaks) sheet.AddManualRowPageBreak(row, save: false);
        foreach (int column in columnBreaks) sheet.AddManualColumnPageBreak(column, save: false);
        pageBreaks += rowBreaks.Count + columnBreaks.Count;
        omittedPageBreaks = (int)Math.Min(int.MaxValue, omittedPageBreaks + omitted);

        (int First, int Last)? ReadHeaderExtent(XElement table, string axis, int maximum, out List<int> breaks) {
            var breakStyles = new Dictionary<string, bool>(StringComparer.Ordinal);
            var found = new List<int>();
            (int First, int Last)? titles = null;
            long position = 0;
            long? contentColumns = null;
            Visit(table, inHeader: false);
            breaks = found;
            return titles;

            void Visit(XElement container, bool inHeader) {
                foreach (XElement child in container.Elements()) {
                    if (child.Name.Namespace != OdfNamespaces.Table || position >= maximum) continue;
                    string name = child.Name.LocalName;
                    if (name == "table-header-" + axis + "s") Visit(child, inHeader: true);
                    else if (name == "table-" + axis + "s" || name == "table-" + axis + "-group") Visit(child, inHeader);
                    else if (name == "table-" + axis) {
                        long next = SaturatingAdd(position, OdsRepeatModel.Read(child, OdfNamespaces.Table + ("number-" + axis + "s-repeated")));
                        if (inHeader) titles = (titles?.First ?? (int)position + 1, (int)Math.Min(next, maximum));
                        // Excel stores a break with the row or column before it. Repeated ones without content are padding.
                        if (StartsPage((string?)child.Attribute(OdfNamespaces.Table + "style-name"))) {
                            long start = Math.Max(1, position), end = next == position + 1 ? next : axis == "row" ? HasContent(child) ? next : 0 : Math.Min(next, ContentColumns());
                            for (end = Math.Min(end, maximum); start < end && found.Count < MaximumPageBreaks; start++) found.Add((int)start);
                            omitted += Math.Max(0, end - start);
                        }
                        position = next;
                    }
                }
            }

            long ContentColumns() => contentColumns ??= odsSheet.RowRuns.SelectMany(static run => run.CellRuns).Where(static cell => !cell.IsCovered && !IsBlankCellRun(cell))
                .Select(static cell => SaturatingAdd(cell.StartColumn, Math.Max(cell.RepeatCount, cell.ColumnSpan))).DefaultIfEmpty().Max();

            static bool HasContent(XElement row) => row.Elements(OdfNamespaces.Table + "table-cell").Any(static cell =>
                cell.HasElements || cell.Attribute(OdfNamespaces.Office + "value-type") != null || cell.Attribute(OdfNamespaces.Table + "formula") != null);

            bool StartsPage(string? styleName) {
                if (styleName == null) return false;
                if (!breakStyles.TryGetValue(styleName, out bool starts)) {
                    OdfStyle? style = source.Styles.FindInPart(axis == "row" ? OdfStyleFamily.TableRow : OdfStyleFamily.TableColumn, styleName, "content.xml");
                    starts = style != null && source.Styles.Resolve(style)
                        .Select(item => (string?)item.Element.Element(OdfNamespaces.Style + ("table-" + axis + "-properties"))?.Attribute(OdfNamespaces.Fo + "break-before"))
                        .FirstOrDefault(static value => value != null) == "page";
                    breakStyles.Add(styleName, starts);
                }
                return starts;
            }
        }
    }

    // Fills and borders this far beyond the content decorate the screen. Printing them takes hundreds of empty pages.
    private const int MaximumPrintedBlankRows = 84;
    private const int MaximumPrintedBlankColumns = 30;

    /// <summary>
    /// Finds where the pages of a sheet end. Long runs of equal painted blank cells after its content do not print, nor do
    /// blank cells that only have a conditional format.
    /// </summary>
    private static (int Row, int Column) FindPrintedEnd(OdsDocument source, IReadOnlyList<OdsRowRun> rowRuns, IDictionary<string, bool> paintedStyles) {
        long contentRows = 0, contentColumns = 0;
        foreach (OdsRowRun rowRun in rowRuns) {
            foreach (OdsCellRun cell in rowRun.CellRuns) {
                if (cell.IsCovered || IsBlankCellRun(cell)) continue;
                contentRows = Math.Max(contentRows, SaturatingAdd(rowRun.StartRow, Math.Max(rowRun.RepeatCount, cell.RowSpan)));
                contentColumns = Math.Max(contentColumns, SaturatingAdd(cell.StartColumn, Math.Max(cell.RepeatCount, cell.ColumnSpan)));
            }
        }
        long rows = contentRows, columns = contentColumns;
        foreach (OdsRowRun rowRun in rowRuns) {
            long rowEnd = SaturatingAdd(rowRun.StartRow, rowRun.RepeatCount);
            bool longRun = rowEnd - Math.Max(rowRun.StartRow, contentRows) >= MaximumPrintedBlankRows;
            foreach (OdsCellRun cell in rowRun.CellRuns) {
                if (!IsBlankCellRun(cell) || !PaintsBlankCell(source, cell.StyleName, paintedStyles)) continue;
                long columnEnd = SaturatingAdd(cell.StartColumn, cell.RepeatCount);
                if (longRun || columnEnd - Math.Max(cell.StartColumn, contentColumns) >= MaximumPrintedBlankColumns) continue;
                rows = Math.Max(rows, rowEnd);
                columns = Math.Max(columns, columnEnd);
            }
        }
        return ((int)Math.Min(Math.Max(rows, 1L), 1_048_576L), (int)Math.Min(Math.Max(columns, 1L), 16_384L));
    }

    /// <summary>The paper of a file that names none: Letter where the country of its default text uses it, otherwise A4.</summary>
    private static ExcelPaperSize GetUsualPaperSize(OdsDocument source) {
        string? country = source.GetExistingXml("styles.xml")?.Root?.Element(OdfNamespaces.Office + "styles")?
            .Elements(OdfNamespaces.Style + "default-style")
            .Where(static style => (string?)style.Attribute(OdfNamespaces.Style + "family") == "table-cell")
            .Select(static style => (string?)style.Element(OdfNamespaces.Style + "text-properties")?.Attribute(OdfNamespaces.Fo + "country"))
            .FirstOrDefault();
        return country is "US" or "CA" or "MX" or "PH" or "CL" or "CO" or "VE" ? ExcelPaperSize.Letter : ExcelPaperSize.A4;
    }

    private static ExcelPaperSize? FindExcelPaperSize(double shortSide, double longSide) {
        const double tolerance = 3D;
        for (ExcelPaperSize paper = ExcelPaperSize.Letter; paper <= ExcelPaperSize.B5Jis; paper++) {
            if (!ExcelSheetPageSetup.TryGetPageSize(paper, out OfficePageSize size)) continue;
            double width = size.Width.ToPoints(), height = size.Height.ToPoints();
            if (Math.Abs(Math.Min(width, height) - shortSide) <= tolerance && Math.Abs(Math.Max(width, height) - longSide) <= tolerance)
                return paper;
        }
        return null;
    }

    /// <summary>The height LibreOffice gives a header or footer with its distance to the cells, 0.75 cm.</summary>
    private const double UsualHeaderExtentPoints = 0.75D / 2.54D * 72D;

    /// <summary>The height a shown header or footer takes from the page, with its distance to the cells.</summary>
    private static double ReadHeaderExtent(XElement master, XElement layout, string kind, string innerSide) {
        XElement? story = master.Element(OdfNamespaces.Style + kind);
        if (story == null || !OdfBoolean.ReadCompatible((string?)story.Attribute(OdfNamespaces.Style + "display"), true)) return 0D;
        XElement? properties = layout.Element(OdfNamespaces.Style + (kind + "-style"))?.Element(OdfNamespaces.Style + "header-footer-properties");
        // Spreadsheet applications write a height that holds the space between the header and the cells as well.
        double extent = properties == null ? 0D
            : Math.Max(ReadPagePoints(properties, OdfNamespaces.Svg + "height") ?? ReadPagePoints(properties, OdfNamespaces.Fo + "min-height") ?? 0D,
                ReadPagePoints(properties, OdfNamespaces.Fo + ("margin-" + innerSide)) ?? 0D);
        // A header without a height takes the room of its text. Without that room Excel prints it over the cells.
        return extent > 0D ? extent : UsualHeaderExtentPoints;
    }

    private static double? ReadPagePoints(XElement properties, XName name) =>
        OdfLength.ParseOfficeLength((string?)properties.Attribute(name))?.ToPoints();

    private static uint? ReadPageCount(XElement properties, string name) =>
        uint.TryParse((string?)properties.Attribute(OdfNamespaces.Style + name), NumberStyles.None, CultureInfo.InvariantCulture, out uint count)
            && count <= 32_767U ? count : null;
}
