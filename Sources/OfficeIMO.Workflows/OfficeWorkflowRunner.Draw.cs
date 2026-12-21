using System.Globalization;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static (byte[], OfficeWorkflowConversionEvidence) ConvertDraw(ValidatedRequest request, byte[] input,
        OfficeWorkflowRenderingOptions settings, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        using var stream = new MemoryStream(input, writable: false);
        var loadOptions = new OdfLoadOptions {
            Password = request.UnifiedConversionOptions?.SourcePassword,
            MaxInputBytes = request.Limits.MaxInputBytes,
            MaxXmlCharacters = request.Limits.MaxXmlCharactersInPart
        };
        bool flat = Path.GetExtension(request.InputPath).Equals(".fodg", StringComparison.OrdinalIgnoreCase);
        OdgDocument source = OdgDocument.Load(stream, loadOptions, token);
        var options = settings.Draw ?? new OdgPdfExportOptions();
        int pageCount = source.Pages.Count;
        int maximumPages = options.PdfOptions.MaxGeneratedPages ?? OdgPdfExportOptions.DefaultMaxGeneratedPages;
        var facts = new Dictionary<string, string> {
            ["sourceFormat"] = flat ? "FODG" : "ODG",
            ["sourcePages"] = pageCount.ToString(CultureInfo.InvariantCulture),
            ["maximumPages"] = maximumPages.ToString(CultureInfo.InvariantCulture),
            ["layerVisibility"] = options.ForPrint ? "print" : "screen",
            ["pagePolicy"] = "source-dimensions"
        };
        PdfDocumentConversionResult? conversion = null;
        try {
            conversion = source.ConvertToPdfWithEvidence(options, token);
            var (bytes, evidence) = SerializePdfConversion(conversion, request.Limits.MaxOutputBytes, token, facts);
            if (settings.LossPolicy == OfficeLossPolicy.Fail) evidence.ThrowIfLoss();
            return (bytes, evidence);
        } catch (OdfConversionLossException exception) {
            throw new WorkflowConversionFailureException(exception, new OfficeWorkflowConversionEvidence(exception.Report, facts));
        } catch (OfficeLimitExceededException exception) when (conversion == null && pageCount > maximumPages) {
            // Page admission failed before the converter could produce a report.
            throw new WorkflowConversionFailureException(exception, new OfficeWorkflowConversionEvidence(Array.Empty<OfficeConversionReport>(), facts));
        } catch (Exception exception) when (conversion != null && exception is not WorkflowConversionFailureException and not OperationCanceledException
            and not OutOfMemoryException and not StackOverflowException) {
            throw new WorkflowConversionFailureException(exception, new OfficeWorkflowConversionEvidence(conversion.ConversionReports, facts));
        }
    }
}
