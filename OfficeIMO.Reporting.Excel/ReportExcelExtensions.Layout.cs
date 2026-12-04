using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

public static partial class ReportExcelExtensions {
    /// <summary>Writes one worksheet per prepared page and replaces an existing destination only after a successful export.</summary>
    public static void SaveAsLayoutXlsx(this ReportResult report, string path, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        report.WriteFile(path, ReportOutputs.LayoutXlsx, stream => report.SaveAsLayoutXlsx(stream, cancellationToken), cancellationToken);
    }

    /// <summary>Writes positioned text, rules and images from prepared pages to a caller-owned Excel stream.</summary>
    /// <remarks>Each page has its own worksheet. Textbox edges are rounded to the worksheet grid.</remarks>
    /// <exception cref="ReportException">The prepared output or a representable worksheet layout is unavailable.</exception>
    public static void SaveAsLayoutXlsx(this ReportResult report, Stream destination, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(ReportOutputs.LayoutXlsx);
        cancellationToken.ThrowIfCancellationRequested();
        if (report.Pages.Count == 0) {
            throw new ReportException("REPORT_XLSX_LAYOUT", "Report", "Layout export requires at least one prepared page.");
        }

        using var workbook = ExcelDocument.Create();
        var imageFormats = new Dictionary<byte[], OfficeImageInfo>();
        var textMeasurer = OfficeTextMeasurer.Create(workbook.GetWorkbookDefaultFontInfo());
        for (int pageIndex = 0; pageIndex < report.Pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            string name = "Page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture);
            ExcelSheet sheet = workbook.AddSheet(name);
            WritePage(sheet, report.Pages[pageIndex], name, report.Culture, textMeasurer, imageFormats, cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        workbook.Save(destination);
    }

    private static void WritePage(ExcelSheet sheet, ReportPage page, string location, CultureInfo culture,
        OfficeTextMeasurer textMeasurer, Dictionary<byte[], OfficeImageInfo> imageFormats, CancellationToken token) {
        var grid = ReportExcelPageGrid.Create(sheet, page, location, token);
        ReportExcelPaintOrder.Validate(page, location, token);
        sheet.View.ShowGridlines = false;
        grid.ApplyDimensions(sheet, token);
        ConfigurePrint(sheet.PageSetup, grid.PrintArea(sheet), page);
        foreach (PlacedReportItem item in page.Items) {
            token.ThrowIfCancellationRequested();
            switch (item) {
                case PlacedReportText text:
                    WriteText(sheet, grid.GetCells(text.Rectangle), text, location, culture, textMeasurer, page.UseStandardFontMetrics);
                    break;
                case PlacedReportImage image:
                    WriteImage(sheet, image, location, imageFormats, token);
                    break;
                case PlacedReportRule rule:
                    WriteRule(sheet, rule, location);
                    break;
                default:
                    throw LayoutError(location, "This page contains a drawing that has no qualified worksheet representation.");
            }
        }
    }

    private static void ConfigurePrint(ExcelSheetPageSetup setup, string printArea, ReportPage page) {
        bool landscape = page.Width > page.Height;
        setup.Orientation = landscape ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
        foreach (ExcelPaperSize paper in Enum.GetValues(typeof(ExcelPaperSize))) {
            if (!ExcelPageSetupGeometry.TryResolvePageSize(paper, out var dimensions)) continue;
            dimensions = landscape ? dimensions.Landscape() : dimensions.Portrait();
            if (Math.Abs(dimensions.Width.ToPoints() - page.Width) < .75
                && Math.Abs(dimensions.Height.ToPoints() - page.Height) < .75) {
                setup.PaperSize = paper;
                break;
            }
        }
        var zero = OfficeLength.Zero;
        setup.SetMargins(zero, zero, zero, zero, zero, zero);
        setup.FitToWidth = 1;
        setup.FitToHeight = 1;
        setup.PrintArea = printArea;
    }

    private static void WriteText(ExcelSheet sheet, ReportExcelPageGrid.CellRectangle cells, PlacedReportText text,
        string page, CultureInfo culture, OfficeTextMeasurer measurer, bool fixedFontMetrics) {
        ExcelCell cell = sheet.Cell(cells.Top, cells.Left);
        string location = page + "!" + cell.Address;
        if (text.Appearance.Shadow) {
            throw LayoutError(location, "A shadowed textbox has no equivalent merged cell style.");
        }
        bool wrapText = ValidateTextFit(text, measurer, fixedFontMetrics, location);
        if (cells.Top != cells.Bottom || cells.Left != cells.Right) {
            sheet.Range(cells.Top, cells.Left, cells.Bottom, cells.Right).Merge();
        }
        WriteCellValue(cell, text, culture, location);
        if (wrapText) cell.SetWrapText();
        cell.SetFontSize(OfficeLength.Points(text.FontSize))
            .SetHorizontalAlignment(text.Alignment switch {
                ReportTextAlignment.Right => ExcelHorizontalAlignment.Right,
                ReportTextAlignment.Center => ExcelHorizontalAlignment.Center,
                _ => ExcelHorizontalAlignment.Left
            })
            .SetVerticalAlignment(ExcelVerticalAlignment.Top);
        if (text.Bold) cell.SetBold();
        if (text.Decoration.Underline) cell.SetUnderline();
        if (text.Appearance.Italic) cell.SetItalic();
        if (text.Appearance.FontFamily is { } family) cell.SetFontFamily(family);
        if (text.Appearance.TextRgb is int color) cell.SetColor(Rgb(color));
        if (text.Appearance.BackgroundRgb is int fill) cell.SetFillColor(Rgb(fill));
        if (text.Appearance.Frame) {
            sheet.Range(cells.Top, cells.Left, cells.Bottom, cells.Left).SetBorder(ExcelCellBorders.Left, ExcelBorderStyle.Thin);
            sheet.Range(cells.Top, cells.Right, cells.Bottom, cells.Right).SetBorder(ExcelCellBorders.Right, ExcelBorderStyle.Thin);
        }
        WriteHorizontalBorder(sheet, cells.Top, cells, ExcelCellBorders.Top, text.Decoration.Top, text.Appearance.Frame);
        WriteHorizontalBorder(sheet, cells.Bottom, cells, ExcelCellBorders.Bottom, text.Decoration.Bottom, text.Appearance.Frame);
    }

    private static bool ValidateTextFit(PlacedReportText text, OfficeTextMeasurer measurer, bool fixedFontMetrics, string location) {
        if (text.Value.Length == 0) return false;
        if (text.Value.Length > CoerceValueHelper.SharedStringCharacterLimit) {
            throw LayoutError(location, "The textbox exceeds the text limit of an Excel cell.");
        }

        OfficeFontStyle face = (text.Bold ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
            | (text.Appearance.Italic ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        var font = new OfficeFontInfo(text.Appearance.FontFamily ?? measurer.FallbackFontInfo.FamilyName, text.FontSize, face);
        var style = measurer.CreateStyle(font, 72d);
        var lines = OfficeTextLayoutEngine.MeasureUnwrappedLines(text.Value, text.FontSize, (line, _) => measurer.MeasureWidth(line, style));
        if (lines.Count > 254) throw LayoutError(location, "The textbox exceeds the line limit of an Excel cell.");
        ReportRectangle bounds = ReportExcelPageGrid.Snap(text.Rectangle);
        const double cellPadding = 3.75; // Five pixels of Excel cell padding at 96 DPI.
        double lineHeight = fixedFontMetrics && lines.Count == 1 ? text.FontSize : measurer.MeasureLineHeight(style);
        if (lines.Count * lineHeight > bounds.Height + .01) {
            throw LayoutError(location, "The worksheet textbox is too short to show its content.");
        }
        if (lines.Any(line => line.Width + cellPadding > bounds.Width + .01)) {
            throw LayoutError(location, text.ClipOverflow
                ? "The textbox needs single-line clipping, which has no qualified worksheet representation."
                : "The worksheet textbox is too narrow to show its content at the report font size.");
        }
        return lines.Count > 1;
    }

    private static void WriteHorizontalBorder(ExcelSheet sheet, int row, ReportExcelPageGrid.CellRectangle cells,
        ExcelCellBorders edge, ReportLineStyle style, bool frame) {
        if (style == ReportLineStyle.None && !frame) return;
        sheet.Range(row, cells.Left, row, cells.Right).SetBorder(edge,
            style == ReportLineStyle.Double ? ExcelBorderStyle.Double : ExcelBorderStyle.Thin);
    }

    private static void WriteImage(ExcelSheet sheet, PlacedReportImage image, string location,
        Dictionary<byte[], OfficeImageInfo> formats, CancellationToken token) {
        if (!formats.TryGetValue(image.Bytes, out var info)) {
            if (!OfficeImageReader.TryValidateContent(image.Bytes, null, token, out info)) {
                throw LayoutError(location, "The picture has an invalid or unsupported image payload.");
            }
            formats.Add(image.Bytes, info);
        }
        ReportRectangle bounds = image.Rectangle;
        try {
            sheet.AddImage(OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top), image.Bytes, new ExcelImageOptions {
                Width = OfficeLength.Points(bounds.Width),
                Height = OfficeLength.Points(bounds.Height),
                ContentType = info.MimeType,
                Deduplicate = true
            });
        } catch (ArgumentException ex) {
            throw new ReportException("REPORT_XLSX_LAYOUT", location, "The picture cannot be represented in the worksheet drawing format.", ex);
        }
    }

    private static void WriteRule(ExcelSheet sheet, PlacedReportRule rule, string location) {
        var bounds = rule.Rectangle;
        try {
            sheet.AddAbsoluteLine(OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top),
                OfficeLength.Points(bounds.Width), OfficeLength.Points(bounds.Height), OfficeLength.Points(rule.Thickness));
        } catch (ArgumentOutOfRangeException ex) {
            throw new ReportException("REPORT_XLSX_LAYOUT", location, "A rule's geometry exceeds the worksheet drawing range.", ex);
        }
    }

    private static OfficeColor Rgb(int rgb) => OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);

    internal static ReportException LayoutError(string location, string message) => new("REPORT_XLSX_LAYOUT", location, message);
}
