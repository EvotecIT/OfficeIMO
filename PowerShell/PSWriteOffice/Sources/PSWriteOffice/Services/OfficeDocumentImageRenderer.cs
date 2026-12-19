using OfficeIMO.Html.Pdf;
using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Html;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.Visio;
using OfficeIMO.Word;
using PSWriteOffice.Foundation;

namespace PSWriteOffice.Services;

/// <summary>Maps shared selectors to the native image owners; Core retains batch budgets and deadlines.</summary>
internal static class OfficeDocumentImageRenderer {
    internal static IReadOnlyList<OfficeImageExportResult> Render(object document, OfficeImageExportFormat format,
        OfficeDocumentImageOptions options, OfficePageRange? pages, OfficeSheetSelector[]? sheets,
        string? range, string? chart, CancellationToken token) {
        var results = new List<OfficeImageExportResult>();
        OfficePageSelector? selector = pages == null ? null : OfficePageSelector.Parse(pages.ToString());
        switch (document) {
            case WordDocument word when chart != null:
                RenderCharts(word.Charts.Where(item => IsChart(item.Name, chart)).ToArray(), chart, "the Word document",
                    (item, cancellation) => item.ToImage(ChartOptions(options.Word, format), cancellation), results, token, options.Word);
                break;
            case WordDocument word:
                options.Word.Format = format;
                if (selector != null) options.Word.PageSelector = selector;
                results.AddRange(word.ToImages(options.Word, token));
                break;
            case PowerPointDocument slides when chart != null:
                RenderCharts(slides.Slides.SelectMany(slide => slide.Charts).Where(item => IsChart(item.Name, chart)).ToArray(), chart,
                    "the presentation slides", (item, cancellation) => item.ToImage(ChartOptions(options.PowerPoint, format), cancellation), results, token,
                    options.PowerPoint);
                break;
            case PowerPointDocument slides:
                options.PowerPoint.Format = format;
                if (selector != null) options.PowerPoint.PageSelector = selector;
                results.AddRange(slides.ToImages(options.PowerPoint, token));
                break;
            case PdfDocument pdf:
                options.Pdf.Format = format;
                if (selector != null) options.Pdf.PageSelector = selector;
                results.AddRange(pdf.ToImages(options.Pdf, token));
                break;
            case HtmlConversionDocument html:
                options.Html.Format = format;
                if (selector != null) options.Html.PageSelector = selector;
                results.AddRange(html.ToImages(options.Html, token));
                break;
            case ExcelDocument excel:
                options.Excel.Format = format;
                // Positions count hidden worksheets, so a resolved sheet always selects itself, whatever its name holds.
                ExcelSheet[]? selected = sheets?.Select(sheet => sheet.Resolve(excel.Sheets, value => value.Name)).ToArray();
                if (selected != null) {
                    List<ExcelSheet> all = excel.Sheets.ToList();
                    options.Excel.PageSelector = OfficePageSelector.Parse(string.Join(",",
                        selected.Select(sheet => (all.IndexOf(sheet) + 1).ToString(System.Globalization.CultureInfo.InvariantCulture))));
                }
                if (range != null) {
                    options.Excel.Range = range;
                    options.Excel.Scope = ExcelImageExportScope.Range;
                }
                if (chart == null) results.AddRange(excel.ToImages(options.Excel, token));
                else {
                    // A selector from -Sheet or the options picks the worksheets in its own order, hidden ones included.
                    IReadOnlyList<ExcelSheet> allSheets = excel.Sheets;
                    IEnumerable<ExcelSheet> chartSheets = selected
                        ?? options.Excel.PageSelector?.Resolve(allSheets.Select(sheet => sheet.Name).ToArray(), options.Excel.MaxOutputs)
                            .Select(number => allSheets[number - 1])
                        ?? allSheets.Where(sheet => !sheet.Hidden || (options.Excel.HiddenContent & ExcelHiddenContent.Sheets) != 0);
                    var charts = chartSheets.Select(sheet => sheet.GetChart(chart)
                        ?? throw new PSArgumentException("Chart '" + chart + "' does not exist on sheet '" + sheet.Name + "'.")).ToArray();
                    RenderCharts(charts, chart, "the workbook", (item, cancellation) => item.ToImage(ChartOptions(options.Excel, format), cancellation),
                        results, token, options.Excel);
                }
                break;
            case VisioDocument visio:
                options.Visio.Format = format;
                if (selector != null) options.Visio.PageSelector = selector;
                results.AddRange(visio.ToImages(options.Visio, token));
                break;
            default: throw new PSArgumentException("The document has no native image exporter.");
        }
        return results.AsReadOnly();
    }

    /// <summary>Carries the shared settings captured for the document format into the chart image options.</summary>
    private static OfficeChartImageExportOptions ChartOptions(OfficeImageExportOptions source, OfficeImageExportFormat format) {
        var options = new OfficeChartImageExportOptions(source);
        options.Format = format;
        // The page or sheet selection picked the charts; one chart is one image.
        options.PageSelector = null;
        return options;
    }

    private static bool IsChart(string? name, string requested) => string.Equals(name, requested, StringComparison.OrdinalIgnoreCase);

    private static void RenderCharts<TChart>(TChart[] charts, string requested, string location,
        Func<TChart, CancellationToken, OfficeImageExportResult> render, List<OfficeImageExportResult> results,
        CancellationToken token, OfficeImageExportOptions options) {
        if (charts.Length == 0) throw new PSArgumentException("Chart '" + requested + "' does not exist in " + location + ".");
        // One image per chart, under the same output count and raster budget as the document export.
        if (charts.Length > options.MaxOutputs)
            throw new OfficeLimitExceededException(OfficeLimitOwners.ImageExportBatch, nameof(options.MaxOutputs), options.MaxOutputs, charts.Length,
                "The selection has " + charts.Length + " charts, more than MaxOutputs (" + options.MaxOutputs + ").");
        long pixels = 0;
        foreach (TChart item in charts) {
            token.ThrowIfCancellationRequested();
            OfficeImageExportResult image = render(item, token);
            pixels += (long)image.Width * image.Height;
            if (pixels > options.MaxTotalRasterPixels)
                throw new OfficeLimitExceededException(OfficeLimitOwners.ImageExportBatch, nameof(options.MaxTotalRasterPixels), options.MaxTotalRasterPixels, pixels,
                    "The chart images exceed MaxTotalRasterPixels (" + options.MaxTotalRasterPixels + ").");
            results.Add(image);
        }
    }
}
