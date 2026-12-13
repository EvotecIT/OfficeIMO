using System.Data;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Rtf;
using OfficeIMO.Reporting.Word;

namespace OfficeIMO.Reporting.Tests;

/// <summary>Runs the output writers on an already evaluated report, so engine tests can check several writers on one result.</summary>
internal static class ReportResultExports {
    private delegate ReportWritten Writer(ReportResult report, Stream destination, CancellationToken token);

    internal static DataTable CopyData(this ReportResult report, string datasetName) => report.GetDataset(datasetName).Copy();

    internal static OfficeConversionReport SaveAsPdf(this ReportResult report, Stream destination,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.Pdf, (r, d, t) => ReportPdfExtensions.WritePdf(r, d, lossPolicy, t), false, token);

    internal static OfficeConversionReport SaveAsPdf(this ReportResult report, string path, OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail) =>
        ToFile(path, stream => report.SaveAsPdf(stream, lossPolicy));

    internal static OfficeConversionReport SaveAsLayoutXlsx(this ReportResult report, Stream destination,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.ExcelPages, (r, d, t) => ReportExcelExtensions.WritePages(r, d, lossPolicy, t), false, token);

    internal static OfficeConversionReport SaveAsLayoutXlsx(this ReportResult report, string path,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail, CancellationToken token = default) =>
        ToFile(path, stream => report.SaveAsLayoutXlsx(stream, lossPolicy, token));

    internal static OfficeConversionReport SaveAsTabularXlsx(this ReportResult report, Stream destination, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.ExcelData, ReportExcelExtensions.WriteData, false, token);

    internal static OfficeConversionReport SaveAsTabularXlsx(this ReportResult report, string path) =>
        ToFile(path, stream => report.SaveAsTabularXlsx(stream));

    internal static OfficeConversionReport SaveAsDocx(this ReportResult report, Stream destination,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.Word, ReportDocxWriter.Write, lossPolicy == OfficeLossPolicy.Fail, token);

    internal static OfficeConversionReport SaveAsDocx(this ReportResult report, string path, OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail) =>
        ToFile(path, stream => report.SaveAsDocx(stream, lossPolicy));

    internal static OfficeConversionReport SaveAsRtf(this ReportResult report, Stream destination,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.Rtf, ReportRtfWriter.Write, lossPolicy == OfficeLossPolicy.Fail, token);

    internal static OfficeConversionReport SaveAsRtf(this ReportResult report, string path, OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail) =>
        ToFile(path, stream => report.SaveAsRtf(stream, lossPolicy));

    internal static OfficeConversionReport SaveAsFixedHtml(this ReportResult report, Stream destination, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.HtmlPages, ReportFixedHtmlWriter.Write, false, token);

    internal static OfficeConversionReport SaveAsFixedHtml(this ReportResult report, string path) =>
        ToFile(path, stream => report.SaveAsFixedHtml(stream));

    internal static OfficeConversionReport SaveAsFlowHtml(this ReportResult report, Stream destination, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.HtmlResponsive, ReportFlowHtmlWriter.Write, false, token);

    internal static OfficeConversionReport SaveAsFlowHtml(this ReportResult report, string path) =>
        ToFile(path, stream => report.SaveAsFlowHtml(stream));

    internal static OfficeConversionReport SaveAsDataJson(this ReportResult report, Stream destination, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.Json, ReportDataExportExtensions.WriteJson, false, token);

    internal static OfficeConversionReport SaveAsDataJson(this ReportResult report, string path) =>
        ToFile(path, stream => report.SaveAsDataJson(stream));

    internal static OfficeConversionReport SaveAsDataXml(this ReportResult report, Stream destination, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.Xml, ReportDataExportExtensions.WriteXml, false, token);

    internal static OfficeConversionReport SaveAsDataXml(this ReportResult report, string path) =>
        ToFile(path, stream => report.SaveAsDataXml(stream));

    internal static OfficeConversionReport SaveAsCsv(this ReportResult report, string datasetName, Stream destination, CancellationToken token = default) =>
        Write(report, destination, ReportOutputs.Csv, (r, d, t) => ReportCsvExtensions.Write(r, datasetName, d, t), false, token);

    internal static OfficeConversionReport SaveAsCsv(this ReportResult report, string datasetName, string path) =>
        ToFile(path, stream => report.SaveAsCsv(datasetName, stream));

    internal static IReadOnlyList<OfficeImageExportResult> ToPagePngs(this ReportResult report, double dpi = 96d, int? page = null) =>
        ReportPdfExtensions.RenderPages(report, new ReportImageExportOptions { Scale = dpi / 96d, LossPolicy = OfficeLossPolicy.Fail, PageSelector = page is { } number
                ? OfficePageSelector.Parse(number.ToString(System.Globalization.CultureInfo.InvariantCulture)) : null },
            (pdf, options) => OfficeIMO.Pdf.PdfImageExportExtensions.ToImages(pdf, options), out _, default);

    internal static OfficeConversionReport SaveRdl(ReportDocument definition, Stream destination,
        OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail, CancellationToken token = default) {
        var (bytes, report) = RdlWriter.Build(definition, lossPolicy, token);
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, bytes, token);
        return report;
    }

    internal static OfficeConversionReport SaveRdl(ReportDocument definition, string path, OfficeLossPolicy lossPolicy = OfficeLossPolicy.Fail) =>
        ToFile(path, stream => SaveRdl(definition, stream, lossPolicy));

    private static OfficeConversionReport Write(ReportResult report, Stream destination, ReportOutputs output, Writer write,
        bool rejectOmissions, CancellationToken token) {
        ArgumentNullException.ThrowIfNull(report);
        ArgumentNullException.ThrowIfNull(destination);
        report.Require(output);
        using var buffer = new MemoryStream();
        var written = write(report, buffer, token);
        var conversion = new OfficeConversionReport("Report", output.ToString(), null, written.Items,
            diagnostics: ReportExporter.Merge(report, output, written.Diagnostics));
        if (rejectOmissions && conversion.Diagnostics.Any(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission)) conversion.ThrowIfLoss();
        OfficeStreamWriter.WriteAllBytesWithCancellation(destination, buffer.ToArray(), token);
        return conversion;
    }

    private static OfficeConversionReport ToFile(string path, Func<Stream, OfficeConversionReport> write) {
        OfficeConversionReport? report = null;
        OfficeFileCommit.WriteAtomically(path, stream => report = write(stream), default);
        return report!.WithOutputPath(path);
    }
}
