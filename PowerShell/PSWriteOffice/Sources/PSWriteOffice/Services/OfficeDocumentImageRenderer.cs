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
        switch (document) {
            case WordDocument word when chart != null:
                RenderCharts(word.Charts.Where(item => IsChart(item.Name, chart)).ToArray(), chart, "the Word document",
                    (item, cancellation) => item.ToImage(ChartOptions(options.Word, format), cancellation), results, token, options.Word);
                break;
            case WordDocument word:
                if (pages != null) options.Word.PageSelection = pages.Selection;
                word.ToImages(format, results.Add, options.Word, token);
                break;
            case PowerPointDocument slides when chart != null:
                RenderCharts(slides.Slides.SelectMany(slide => slide.Charts).Where(item => IsChart(item.Name, chart)).ToArray(), chart,
                    "the presentation slides", (item, cancellation) => item.ToImage(ChartOptions(options.PowerPoint, format), cancellation), results, token,
                    options.PowerPoint);
                break;
            case PowerPointDocument slides:
                if (pages != null) options.PowerPoint.SlideNumbers = pages.Selection.Resolve(slides.Slides.Count);
                slides.ToImages(format, results.Add, options.PowerPoint, token);
                break;
            case PdfDocument pdf:
                options.Pdf.Format = format;
                if (pages != null) options.Pdf.PageSelector = OfficePageSelector.Parse(pages.ToString());
                results.AddRange(pdf.ToImages(options.Pdf, token));
                break;
            case HtmlConversionDocument html:
                if (pages != null) options.Html.PageSelection = pages.Selection.Ranges
                    .SelectMany(range => Enumerable.Range(range.FirstPage, range.LastPage - range.FirstPage + 1)).ToArray();
                html.ToImages(format, results.Add, options.Html, token);
                break;
            case ExcelDocument excel:
                if (sheets != null) options.Excel.SheetNames = sheets.Select(sheet => sheet.Resolve(excel.Sheets, value => value.Name).Name).ToArray();
                if (range != null) options.Excel.Range = range;
                if (chart == null) excel.ToImages(format, results.Add, options.Excel, token);
                else {
                    var selected = options.Excel.SheetNames == null ? excel.Sheets.Where(sheet => !sheet.Hidden || options.Excel.IncludeHiddenSheets)
                        : options.Excel.SheetNames.Select(name => excel[name]);
                    var charts = selected.Select(sheet => sheet.GetChart(chart)
                        ?? throw new PSArgumentException("Chart '" + chart + "' does not exist on sheet '" + sheet.Name + "'.")).ToArray();
                    OfficeImageExportBatchProcessor.ForEachOrdered(charts, 1,
                        (item, _, cancellation) => item.ToImage(ChartOptions(options.Excel, format), cancellation), results.Add, token, options.Excel);
                }
                break;
            case VisioDocument visio:
                if (pages == null) visio.ToImages(format, results.Add, options.Visio, token);
                else {
                    IReadOnlyList<int> numbers = pages.Selection.Resolve(visio.Pages.Count);
                    var budget = new OfficeImageExportEncodingBudget(options.Visio.MaximumTotalEncodedBytes);
                    OfficeImageExportBatchProcessor.ForEachOrdered(numbers, options.Visio.MaximumDegreeOfParallelism,
                        (number, _, cancellation) => VisioImageExportEngine.Render(visio.Pages[number - 1], format, options.Visio,
                            visio.Pages[number - 1].Name, "Visio page " + number, cancellation, budget),
                        results.Add, token, options.Visio);
                }
                break;
            default: throw new PSArgumentException("The document has no native image exporter.");
        }
        return results.AsReadOnly();
    }

    /// <summary>Carries the shared settings captured for the document format into the chart image options.</summary>
    private static OfficeChartImageExportOptions ChartOptions(OfficeImageExportOptions source, OfficeImageExportFormat format) {
        OfficeChartImageExportOptions options = source.CopyImageExportOptionsTo(new OfficeChartImageExportOptions());
        options.Format = format;
        return options;
    }

    private static bool IsChart(string? name, string requested) => string.Equals(name, requested, StringComparison.OrdinalIgnoreCase);

    private static void RenderCharts<TChart>(TChart[] charts, string requested, string location,
        Func<TChart, CancellationToken, OfficeImageExportResult> render, List<OfficeImageExportResult> results,
        CancellationToken token, OfficeImageExportOptions options) {
        if (charts.Length == 0) throw new PSArgumentException("Chart '" + requested + "' does not exist in " + location + ".");
        OfficeImageExportBatchProcessor.ForEachOrdered(charts, 1, (item, _, cancellation) => render(item, cancellation),
            results.Add, token, options);
    }
}
