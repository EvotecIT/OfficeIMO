using System.Text.Json;
using System.Xml;
using OfficeIMO.Reporting;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Csv;
using OfficeIMO.Reporting.Excel;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Rtf;
using OfficeIMO.Reporting.Word;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    // Local RPT, RDL and RDLC files with supplied or saved rows. Never runs a query or connects to a server.
    private static readonly IOfficeConversionRoute[] ReportRoutes = new[] { "pdf", "xlsx", "docx", "html", "rtf", "csv", "json", "xml" }
        .Select(target => (IOfficeConversionRoute)new ReportRoute("report-" + target, target)).ToArray();

    private sealed class ReportRoute(string id, string target) : IOfficeConversionRoute, IOfficeConversionArtifactValidation {
        public string Id => id;

        public async Task<OfficeConversionReport> ConvertAsync(Stream source, Stream destination, OfficeConversionOptions options,
            CancellationToken cancellationToken = default) {
            var settings = options.RouteOptions switch {
                null => new OfficeReportExportOptions(),
                OfficeReportExportOptions supplied => supplied,
                _ => throw new ArgumentException("This route requires OfficeReportExportOptions.", nameof(options))
            };
            if (settings.DataPath != null && options.TargetPath != null && OfficePathIdentity.AreEquivalent(settings.DataPath, options.TargetPath))
                throw new ArgumentException("The destination is also an input file. Choose another name.", nameof(options));
            bool crystal = string.Equals(Path.GetExtension(options.SourceName), ".rpt", StringComparison.OrdinalIgnoreCase);
            if (!crystal && (settings.Crystal.UseSavedData || settings.Crystal.FormatKey != null))
                throw new ArgumentException("Saved data and the format key apply to Crystal reports only.", nameof(options));

            ReportDocument report = crystal ? CrystalReport.Load(source, settings.Crystal, cancellationToken)
                : RdlReport.Load(source, settings.UseUntrustedLimits ? RdlReportLoadOptions.UntrustedDefaults : null, cancellationToken);
            report = report.WithData(settings.ReadData(report, cancellationToken));
            return await (target switch {
                "pdf" => report.SaveAsPdfAsync(destination, Shared(new ReportPdfExportOptions(), settings, options), cancellationToken),
                "xlsx" => report.SaveAsExcelAsync(destination, Shared(new ReportExcelExportOptions { Layout = settings.ExcelLayout }, settings, options), cancellationToken),
                "docx" => report.SaveAsWordAsync(destination, Shared(new ReportWordExportOptions(), settings, options), cancellationToken),
                "html" => report.SaveAsHtmlAsync(destination, Shared(new ReportHtmlExportOptions { Layout = settings.HtmlLayout }, settings, options), cancellationToken),
                "rtf" => report.SaveAsRtfAsync(destination, Shared(new ReportRtfExportOptions(), settings, options), cancellationToken),
                "csv" => report.SaveAsCsvAsync(destination, Shared(new ReportCsvExportOptions { DatasetName = settings.DatasetName }, settings, options), cancellationToken),
                "json" => report.SaveAsJsonAsync(destination, Shared(new ReportDataExportOptions(), settings, options), cancellationToken),
                _ => report.SaveAsXmlAsync(destination, Shared(new ReportDataExportOptions(), settings, options), cancellationToken)
            }).ConfigureAwait(false);
        }

        private static T Shared<T>(T target, OfficeReportExportOptions report, OfficeConversionOptions conversion) where T : OfficeOutputOptions {
            target.LossPolicy = conversion.LossPolicy;
            target.MaxOutputBytes = conversion.MaxOutputBytes;
            target.Culture = report.Culture ?? conversion.Culture;
            return target;
        }

        // PDF, DOCX, XLSX and HTML are reopened by the converter. The other targets have no shared validator.
        public Task<bool> TryValidateArtifactAsync(Stream output, OfficeConversionOptions options, CancellationToken token) {
            if (target is "pdf" or "docx" or "xlsx" or "html") return Task.FromResult(false);
            token.ThrowIfCancellationRequested();
            output.Position = 0;
            if (target == "json") {
                using var json = JsonDocument.Parse(output, new JsonDocumentOptions { MaxDepth = 64 });
            } else if (target == "xml") {
                using var reader = XmlReader.Create(output, new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, CloseInput = false
                });
                while (reader.Read()) token.ThrowIfCancellationRequested();
            }
            output.Position = output.Length;
            return Task.FromResult(true);
        }
    }
}
