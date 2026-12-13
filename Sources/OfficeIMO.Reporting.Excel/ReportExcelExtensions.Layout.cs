using System.Diagnostics;
using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Excel;

public static partial class ReportExcelExtensions {
    /// <summary>Writes editable worksheets for the prepared pages and returns layout diagnostics.</summary>
    /// <remarks>The destination is replaced only after a successful conversion.</remarks>
    public static OfficeConversionReport SaveAsLayoutXlsx(this ReportResult report, string path,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string destination = Path.GetFullPath(path);
        OfficeConversionReport? conversion = null;
        report.WriteFile(destination, ReportOutputs.LayoutXlsx,
            stream => conversion = WriteLayoutXlsx(report, stream, destination, lossPolicy, cancellationToken), cancellationToken);
        return conversion!;
    }

    /// <summary>Writes editable worksheets, one per prepared page, to a caller-owned stream and returns layout diagnostics.</summary>
    /// <exception cref="ReportException">The prepared output or a representable worksheet layout is unavailable.</exception>
    /// <remarks>
    /// Allow permits measured adjustments to textbox dimensions and font sizes to give overlapping values distinct cells.
    /// The conversion report identifies adjusted boxes and any font substitution.
    /// Allow can reduce the font size of captions and editable numbers to clear a horizontal rule at the authored lower edge.
    /// Allow can move a horizontal rule up to three points above a plain numeric cell when the shifted stroke clears neighboring content.
    /// Allow also permits rectangular cell fills with square corners for rounded boxes whose paint order can be preserved.
    /// A page size that matches no worksheet paper size stops the export; Allow fits that page to the printer's default
    /// paper and reports the substitution.
    /// Visible framed shadows are preserved as worksheet drawings. Incompatible cell values or
    /// overlaps that cannot be separated stop the export. An I/O failure during workbook emission can leave partial stream output.
    /// </remarks>
    public static OfficeConversionReport SaveAsLayoutXlsx(this ReportResult report, Stream destination,
        OfficeConversionLossPolicy lossPolicy = OfficeConversionLossPolicy.Block, CancellationToken cancellationToken = default) =>
        WriteLayoutXlsx(report, destination, null, lossPolicy, cancellationToken);

    private static OfficeConversionReport WriteLayoutXlsx(ReportResult report, Stream destination, string? path,
        OfficeConversionLossPolicy lossPolicy, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        if (lossPolicy is not (OfficeConversionLossPolicy.Block or OfficeConversionLossPolicy.Allow)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        report.Require(ReportOutputs.LayoutXlsx);
        cancellationToken.ThrowIfCancellationRequested();
        if (report.Pages.Count == 0) {
            throw new ReportException("REPORT_XLSX_LAYOUT", "Report", "Layout export requires at least one prepared page.");
        }
        var timer = Stopwatch.StartNew();
        var diagnostics = new List<OfficeDiagnostic>();
        long work = report.WorkLimit;
        using var workbook = ExcelDocument.Create();
        var imageFormats = new Dictionary<byte[], OfficeImageInfo>();
        var textMeasurer = OfficeTextMeasurer.Create(workbook.DefaultFont);
        var verdanaFaces = new Dictionary<OfficeFontStyle, OfficeTrueTypeFont?>();
        for (int pageIndex = 0; pageIndex < report.Pages.Count; pageIndex++) {
            cancellationToken.ThrowIfCancellationRequested();
            string name = "Page " + (pageIndex + 1).ToString(CultureInfo.InvariantCulture);
            ExcelSheet sheet = workbook.AddSheet(name);
            var page = report.Pages[pageIndex];
            ReportBoxApproximations(page, name, lossPolicy, diagnostics, cancellationToken);
            if (page.Items.OfType<PlacedReportText>().Any(text => text.UsesInlineTabs)) {
                if (lossPolicy == OfficeConversionLossPolicy.Block) {
                    throw LayoutError(name, "A worksheet cell cannot reproduce positioned inline tabs.");
                }
                diagnostics.Add(new OfficeDiagnostic("REPORT_XLSX_INLINE_TABS", OfficeDiagnosticSeverity.Warning,
                    "Worksheet cells replace inline tabs with spaces.", name,
                    lossKind: OfficeConversionLossKind.Omission));
            }
            var layout = new ReportExcelTextLayout(page, name, textMeasurer, lossPolicy, diagnostics, verdanaFaces, cancellationToken);
            page = layout.AdjustPage(ref work, cancellationToken, out var authoredRuleEdges);
            ExcelPaperSize? paper = MatchPaper(page);
            WritePage(sheet, page, name, paper, report.Culture, layout, authoredRuleEdges, imageFormats, ref work, cancellationToken);
            if (paper is null) {
                // Excel stores a paper code, not custom dimensions, so fitting the page to another paper changes its scale.
                const string message = "No worksheet paper size matches the report page; printing fits the page to the printer's default paper.";
                if (lossPolicy == OfficeConversionLossPolicy.Block) {
                    throw new ReportException("REPORT_XLSX_PAPER_SIZE", name, message);
                }
                diagnostics.Add(new OfficeDiagnostic("REPORT_XLSX_PAPER_SIZE", OfficeDiagnosticSeverity.Warning, message, name,
                    lossKind: OfficeConversionLossKind.Approximation));
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        using var package = new MemoryStream();
        workbook.Save(package);
        cancellationToken.ThrowIfCancellationRequested();
        ReportResult.WriteBytes(destination, package.ToArray(), cancellationToken);
        return new OfficeConversionReport("Prepared report", "XLSX layout", path, report.Pages.Count, timer.Elapsed, diagnostics);
    }

    private static void ReportBoxApproximations(ReportPage page, string pageName, OfficeConversionLossPolicy lossPolicy,
        List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        for (int index = 0; index < page.Items.Count; index++) {
            token.ThrowIfCancellationRequested();
            if (page.Items[index] is not PlacedReportFilledBox box) continue;
            string location = pageName + " item " + (index + 1).ToString(CultureInfo.InvariantCulture);
            if (box.CornerRadius > 0) {
                if (lossPolicy == OfficeConversionLossPolicy.Block) {
                    throw LayoutError(location, box.FillRgb.HasValue
                        ? "The worksheet layout cannot represent a positioned box fill with rounded corners."
                        : "The worksheet layout cannot represent a positioned box outline with rounded corners.");
                }
                diagnostics.Add(new OfficeDiagnostic("REPORT_XLSX_BOX_ROUNDING", OfficeDiagnosticSeverity.Warning,
                    box.FillRgb.HasValue ? "The worksheet uses a rectangular cell fill with square corners for the rounded box."
                        : "The worksheet uses a rectangular border with square corners for the rounded outline.",
                    location, lossKind: OfficeConversionLossKind.Omission));
            }
            if (box.Stroke is { } stroke) {
                bool changesWidth = Math.Abs(stroke.Thickness - 1) > .001;
                if (changesWidth && lossPolicy == OfficeConversionLossPolicy.Block) {
                    throw LayoutError(location, "The worksheet layout can only represent a one-point box outline with a thin cell border.");
                }
                diagnostics.Add(new OfficeDiagnostic("REPORT_XLSX_BOX_OUTLINE",
                    changesWidth ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Information,
                    "The worksheet uses thin borders along the snapped cell edges for the box outline.",
                    location, lossKind: OfficeConversionLossKind.Approximation));
            }
        }
    }

    private static void WritePage(ExcelSheet sheet, ReportPage page, string location, ExcelPaperSize? paper, CultureInfo culture,
        ReportExcelTextLayout textLayout, IReadOnlyDictionary<int, double>? authoredRuleEdges, Dictionary<byte[], OfficeImageInfo> imageFormats,
        ref long remainingWork, CancellationToken token) {
        var grid = ReportExcelPageGrid.Create(sheet, page, location, token);
        var ruleClearance = ReportExcelPaintOrder.Validate(page, location, authoredRuleEdges is not null, ref remainingWork, token, authoredRuleEdges);
        ReportExcelPaintOrder.ValidateCellFills(page, location, ref remainingWork, token);
        sheet.View.ShowGridlines = false;
        grid.ApplyDimensions(sheet, token);
        ConfigurePrint(sheet.PageSetup, grid.PrintArea(sheet), page, paper);
        for (int index = 0; index < page.Items.Count; index++) {
            token.ThrowIfCancellationRequested();
            switch (page.Items[index]) {
                case PlacedReportText text:
                    double? bottom = ruleClearance?.TryGetValue(index, out double edge) == true ? edge : null;
                    WriteText(sheet, grid.GetCells(text.Rectangle), text, location, culture, textLayout, bottom, ref remainingWork, token);
                    break;
                case PlacedReportImage image:
                    if (image.Hyperlink is { } target) SpendLayoutWork(ref remainingWork, (long)target.Length + (image.ToolTip?.Length ?? 0), location);
                    WriteImage(sheet, image, location, imageFormats, token);
                    break;
                case PlacedReportRule rule:
                    WriteRule(sheet, rule, location);
                    break;
                case PlacedReportFilledBox box:
                    WriteBox(sheet, grid.GetCells(box.Rectangle), box, location, ref remainingWork, token);
                    break;
                default:
                    throw LayoutError(location, "This page contains a drawing that has no qualified worksheet representation.");
            }
        }
    }

    /// <summary>Finds the worksheet paper size with the page's dimensions in its printed orientation.</summary>
    private static ExcelPaperSize? MatchPaper(ReportPage page) {
        bool landscape = page.Width > page.Height;
#if NET5_0_OR_GREATER
        var sizes = Enum.GetValues<ExcelPaperSize>();
#else
        var sizes = (ExcelPaperSize[])Enum.GetValues(typeof(ExcelPaperSize));
#endif
        foreach (var paper in sizes) {
            if (!ExcelSheetPageSetup.TryGetPageSize(paper, out var dimensions)) continue;
            dimensions = landscape ? dimensions.Landscape() : dimensions.Portrait();
            if (Math.Abs(dimensions.Width.ToPoints() - page.Width) < .75
                && Math.Abs(dimensions.Height.ToPoints() - page.Height) < .75) {
                return paper;
            }
        }
        return null;
    }

    private static void ConfigurePrint(ExcelSheetPageSetup setup, string printArea, ReportPage page, ExcelPaperSize? paper) {
        setup.Orientation = page.Width > page.Height ? OfficePageOrientation.Landscape : OfficePageOrientation.Portrait;
        if (paper is { } size) setup.PaperSize = size;
        var zero = OfficeLength.Zero;
        setup.Margins(zero, zero, zero, zero, zero, zero);
        setup.FitToWidth = 1;
        setup.FitToHeight = 1;
        setup.PrintArea = printArea;
    }

    private static void WriteText(ExcelSheet sheet, ReportExcelPageGrid.CellRectangle cells, PlacedReportText text,
        string page, CultureInfo culture, ReportExcelTextLayout textLayout, double? ruleClearance, ref long remainingWork, CancellationToken token) {
        ExcelCell cell = sheet.Cell(cells.Top, cells.Left);
        string location = page + "!" + cell.Address;
        if (text.Appearance.Shadow) {
            throw LayoutError(location, "A shadowed textbox has no equivalent merged cell style.");
        }
        text = textLayout.PrepareCellText(text, culture, location);
        var fit = textLayout.FitCell(text, location, ref remainingWork, ruleClearance);
        if (cells.Top != cells.Bottom || cells.Left != cells.Right) {
            sheet.Range(cells.Top, cells.Left, cells.Bottom, cells.Right).Merge();
        }
        if (text.StyledRuns is { } styled) {
            cell.RichText(styled.Where(part => part.Text.Length != 0).Select(part => new ExcelRichTextRun(
                ReportExcelTextLayout.WorksheetText(part.Text, text.UsesInlineTabs)) {
                Bold = part.Bold, Italic = text.Appearance.Italic, Underline = text.Decoration.Underline,
                FontFamily = fit.Family, FontSize = OfficeLength.Points(fit.FontSize),
                Color = part.TextRgb is int rgb ? Rgb(rgb) : null
            }));
        } else if (text.Hyperlink is { } target) {
            SpendLayoutWork(ref remainingWork, target.Length + (text.ToolTip?.Length ?? 0), location);
            sheet.SetHyperlink(cells.Top, cells.Left, target, ReportExcelTextLayout.WorksheetText(text.Value, text.UsesInlineTabs),
                style: false, tooltip: text.ToolTip);
        } else {
            WriteCellValue(cell, text.UsesInlineTabs ? text with {
                Value = ReportExcelTextLayout.WorksheetText(text.Value, usesInlineTabs: true)
            } : text, culture, location);
        }
        if (fit.Wrap || text.Alignment == ReportTextAlignment.Justify) cell.WrapText();
        cell.FontSize(OfficeLength.Points(fit.FontSize))
            .HorizontalAlignment(text.Alignment switch {
                ReportTextAlignment.Right => ExcelHorizontalAlignment.Right,
                ReportTextAlignment.Center => ExcelHorizontalAlignment.Center,
                ReportTextAlignment.Justify => ExcelHorizontalAlignment.Justify,
                _ => ExcelHorizontalAlignment.Left
            })
            .VerticalAlignment(ExcelVerticalAlignment.Top);
        if (text.Bold) cell.Bold();
        if (text.Decoration.Underline) cell.Underline();
        if (text.Appearance.Italic) cell.Italic();
        if (fit.Family is { } family) cell.FontFamily(family);
        if (text.Appearance.TextRgb is int color) cell.Color(Rgb(color));
        if (text.Appearance.BackgroundRgb is int fill) WriteFill(sheet, cells, fill, location, ref remainingWork, token);
        OfficeColor? borderColor = text.Appearance.BorderRgb is int borderRgb ? Rgb(borderRgb) : null;
        ExcelBorderStyle? frame = null;
        if (text.Appearance.Frame) {
            frame = text.Appearance.HairlineFrame ? ExcelBorderStyle.Hair : ExcelBorderStyle.Thin;
            sheet.Range(cells.Top, cells.Left, cells.Bottom, cells.Left).Border(ExcelCellBorders.Left, frame.Value, borderColor);
            sheet.Range(cells.Top, cells.Right, cells.Bottom, cells.Right).Border(ExcelCellBorders.Right, frame.Value, borderColor);
        }
        WriteHorizontalBorder(sheet, cells.Top, cells, ExcelCellBorders.Top, text.Decoration.Top, frame, borderColor);
        WriteHorizontalBorder(sheet, cells.Bottom, cells, ExcelCellBorders.Bottom, text.Decoration.Bottom, frame, borderColor);
    }

    private static void WriteFill(ExcelSheet sheet, ReportExcelPageGrid.CellRectangle cells, int fill, string location,
        ref long remainingWork, CancellationToken token) {
        int columns = cells.Right - cells.Left + 1;
        long cellCount = (long)columns * (cells.Bottom - cells.Top + 1);
        SpendLayoutWork(ref remainingWork, cellCount, location);
        var color = Rgb(fill);
        // Fill whole rows in bounded chunks so cancellation is observed while a large background is styled.
        int rowsPerChunk = Math.Max(1, FillChunkCells / columns);
        for (int top = cells.Top; top <= cells.Bottom; top += rowsPerChunk) {
            token.ThrowIfCancellationRequested();
            int bottom = (int)Math.Min(cells.Bottom, (long)top + rowsPerChunk - 1);
            sheet.Range(top, cells.Left, bottom, cells.Right).FillColor(color);
        }
    }

    private static void WriteBox(ExcelSheet sheet, ReportExcelPageGrid.CellRectangle cells, PlacedReportFilledBox box,
        string location, ref long remainingWork, CancellationToken token) {
        if (box.FillRgb is int fill) WriteFill(sheet, cells, fill, location, ref remainingWork, token);
        if (box.Stroke is not { } stroke) return;
        SpendLayoutWork(ref remainingWork, 2L * (cells.Bottom - cells.Top + cells.Right - cells.Left + 2), location);
        var color = Rgb(stroke.Rgb);
        sheet.Range(cells.Top, cells.Left, cells.Bottom, cells.Left).Border(ExcelCellBorders.Left, ExcelBorderStyle.Thin, color);
        sheet.Range(cells.Top, cells.Right, cells.Bottom, cells.Right).Border(ExcelCellBorders.Right, ExcelBorderStyle.Thin, color);
        sheet.Range(cells.Top, cells.Left, cells.Top, cells.Right).Border(ExcelCellBorders.Top, ExcelBorderStyle.Thin, color);
        sheet.Range(cells.Bottom, cells.Left, cells.Bottom, cells.Right).Border(ExcelCellBorders.Bottom, ExcelBorderStyle.Thin, color);
    }

    private static void WriteHorizontalBorder(ExcelSheet sheet, int row, ReportExcelPageGrid.CellRectangle cells,
        ExcelCellBorders edge, ReportLineStyle style, ExcelBorderStyle? frame, OfficeColor? color) {
        ExcelBorderStyle? border = style switch {
            ReportLineStyle.None => frame,
            ReportLineStyle.Double => ExcelBorderStyle.Double,
            _ => ExcelBorderStyle.Thin
        };
        if (border is { } present) sheet.Range(row, cells.Left, row, cells.Right).Border(edge, present, color);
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
            var picture = sheet.AddImage(OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top), image.Bytes, new ExcelImageOptions {
                Width = OfficeLength.Points(bounds.Width),
                Height = OfficeLength.Points(bounds.Height),
                ContentType = info.MimeType,
                Deduplicate = true
            });
            if (image.Hyperlink is { } target) picture.SetHyperlink(new Uri(target, UriKind.Absolute), image.ToolTip);
        } catch (ArgumentException ex) {
            throw new ReportException("REPORT_XLSX_LAYOUT", location, "The picture cannot be represented in the worksheet drawing format.", ex);
        }
    }

    private static void WriteRule(ExcelSheet sheet, PlacedReportRule rule, string location) {
        var bounds = rule.Rectangle;
        try {
            if (rule.Thickness <= 0) throw new ArgumentOutOfRangeException(nameof(rule), "A rule needs a positive thickness.");
            sheet.AddShape(OfficeLength.Points(bounds.Left), OfficeLength.Points(bounds.Top), new ExcelShapeOptions {
                Preset = OfficePresetShapeType.Line,
                Width = OfficeLength.Points(bounds.Width),
                Height = OfficeLength.Points(bounds.Height),
                OutlineColor = Rgb(rule.StrokeRgb),
                OutlineWidth = OfficeLength.Points(rule.Thickness),
                OutlineDashStyle = rule.DashStyle
            });
        } catch (ArgumentOutOfRangeException ex) {
            throw new ReportException("REPORT_XLSX_LAYOUT", location, "A rule's geometry exceeds the worksheet drawing range.", ex);
        }
    }

    private const int FillChunkCells = 4096;

    private static OfficeColor Rgb(int rgb) => OfficeColor.FromRgb((byte)(rgb >> 16), (byte)(rgb >> 8), (byte)rgb);

    internal static ReportException LayoutError(string location, string message) => new("REPORT_XLSX_LAYOUT", location, message);

    internal static void SpendLayoutWork(ref long remainingWork, long amount, string location) {
        remainingWork -= amount;
        if (remainingWork < 0) throw new ReportException("REPORT_WORK_LIMIT", location, "The worksheet layout exceeds the run work limit.");
    }
}
