using System.Globalization;
using OfficeIMO.DjVu;
using OfficeIMO.DjVu.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static (byte[], OfficeWorkflowConversionEvidence) ConvertDjVu(ValidatedRequest request, byte[] input,
        OfficeWorkflowRenderingOptions settings, CancellationToken token) {
        var document = DjVuDocument.Load(input, new DjVuLoadOptions {
            MaxSourceBytes = Math.Min(256L * 1024 * 1024, request.Limits.MaximumInputBytes)
        }, token);
        var options = settings.DjVu?.Clone() ?? new DjVuPdfExportOptions();
        options.MaxOutputBytes = Math.Min(options.MaxOutputBytes, request.Limits.MaximumOutputBytes);
        var facts = new Dictionary<string, string> {
            ["sourceFormat"] = "DjVu", ["sourcePages"] = document.Pages.Count.ToString(CultureInfo.InvariantCulture),
            ["sourceSha256"] = document.SourceSha256, ["pagePolicy"] = "source-dimensions", ["textPolicy"] = "stored-text"
        };
        PdfDocumentConversionResult? conversion = null;
        try {
            conversion = document.ConvertToPdfWithEvidence(options, token);
            var (bytes, evidence) = SerializePdfConversion(conversion, request.Limits.MaximumOutputBytes, token, facts);
            if (settings.LossPolicy == OfficeLossPolicy.Fail) evidence.ThrowIfLoss();
            return (bytes, evidence);
        } catch (Exception exception) when (conversion != null && exception is not WorkflowConversionFailureException and not OperationCanceledException
            and not OutOfMemoryException and not StackOverflowException) {
            throw new WorkflowConversionFailureException(exception, new OfficeWorkflowConversionEvidence(conversion.ConversionReports, facts));
        }
    }
}
