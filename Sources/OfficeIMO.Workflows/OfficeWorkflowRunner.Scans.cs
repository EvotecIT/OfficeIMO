using OfficeIMO.Internal;
using System.Security.Cryptography;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Ocr;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static OperationArtifact CleanScan(ValidatedRequest request, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        var settings = request.ScanCleanup ?? throw new InvalidOperationException("Scan settings are missing.");
        byte[] input = ReadInput(request.InputPath, request.Limits, token);
        if (settings.ExpectedSourceSha256 != null && !string.Equals(settings.ExpectedSourceSha256,
            OfficeRuntimeCompatibility.ToHexString(OfficeRuntimeCompatibility.HashSha256(input)), StringComparison.OrdinalIgnoreCase))
            throw new IOException("The source changed since scan review. Preview the current source before saving.");
        PdfDocument source = PdfDocument.Load(input, request.PdfLoadOptions);
        // Unsupported source security stops here, before any page is rendered to an unprotected copy.
        PdfSourceEncryptionContext? sourceProtection = PdfSourceEncryptionContext.Create(source.GetReadDocument(request.PdfLoadOptions, token), token);
        int pageCount = source.Inspect(request.PdfLoadOptions, token).PageCount;
        var preparation = settings.Preparation;
        if (settings.PageSelector is not null)
            preparation.ReadOptions = ResolveOcrReadSelection(preparation.ReadOptions, settings.PageSelector, pageCount, preparation.MaxPages);
        IReadOnlyList<int> pages = preparation.GetSelectedPages(pageCount);
        if (pages.Count == 0) throw new InvalidOperationException("The scan page selection is empty.");
        if (pages.Count > preparation.MaxPages)
            throw new OfficeLimitExceededException("workflow", nameof(preparation.MaxPages), preparation.MaxPages, pages.Count, "Scan page selection exceeds its page limit.");
        var documents = new List<PdfDocument>();
        long retainedBytes = 0;
        long diagnosticCount = 0;
        long diagnosticCharacters = 0;
        foreach (int page in pages) {
            token.ThrowIfCancellationRequested();
            PdfScanPreview preview = source.PreviewScanAsync(page, preparation, token).GetAwaiter().GetResult();
            PdfDocument output = preview.CreateImagePdf(token);
            retainedBytes = checked(retainedBytes + output.ToBytes().LongLength);
            if (retainedBytes > request.Limits.MaxOutputBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", request.Limits.MaxOutputBytes, message: "Prepared scan pages exceed the output byte budget.");
            documents.Add(output);
            foreach (string message in preview.Diagnostics) {
                token.ThrowIfCancellationRequested();
                string diagnostic = $"Page {page}: {message}";
                diagnosticCount++;
                diagnosticCharacters = checked(diagnosticCharacters + diagnostic.Length);
                if (diagnosticCount > settings.MaxDiagnostics || diagnosticCharacters > settings.MaxDiagnosticCharacters)
                    throw new OfficeLimitExceededException("workflow",
                        diagnosticCount > settings.MaxDiagnostics ? nameof(settings.MaxDiagnostics) : nameof(settings.MaxDiagnosticCharacters),
                        diagnosticCount > settings.MaxDiagnostics ? settings.MaxDiagnostics : settings.MaxDiagnosticCharacters,
                        message: "Prepared scan diagnostics exceed the workflow budget.");
                diagnostics.Add(WorkflowDiagnostics.Create("ScanPreparation", diagnostic, OfficeDiagnosticSeverity.Warning, "scan"));
            }
        }
        PdfDocument result = documents.Count == 1 ? documents[0] : PdfDocument.Merge(documents, token);
        byte[] bytes = result.ToBytes();
        if (sourceProtection != null) bytes = sourceProtection.ProtectGenerated(bytes, request.Limits.MaxOutputBytes, token);
        if (PdfDocument.Load(bytes, request.OutputPdfLoadOptions).Inspect(request.OutputPdfLoadOptions, token).PageCount != pages.Count)
            throw new IOException("The prepared scan page count could not be verified.");
        diagnostics.Add(WorkflowDiagnostics.Create("RasterScanCopy", "Saved rendered page appearances only; native text and interactive content are omitted.", OfficeDiagnosticSeverity.Warning, "scan"));
        return new OperationArtifact(bytes, $"Created a prepared raster copy containing {pages.Count} page(s).", null);
    }
}
