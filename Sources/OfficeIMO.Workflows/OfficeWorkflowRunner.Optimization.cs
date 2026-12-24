using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static OperationArtifact Optimize(
        ValidatedRequest request,
        List<OfficeDiagnostic> diagnostics,
        CancellationToken cancellationToken) {
        byte[] input = ReadInput(request.InputPath, request.Limits, cancellationToken);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfOptimizationOptions options = request.PdfOptimization ?? PdfOptimizationOptions.Create(ToOptimizationProfile(request.OutputProfile));
        options.MaxOutputBytes = Math.Min(options.MaxOutputBytes ?? long.MaxValue, request.Limits.MaxOutputBytes);
        PdfOptimizationActionResult optimization = PdfDocument.Load(input, request.PdfLoadOptions)
            .Optimization.Apply(options, cancellationToken: cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (!optimization.PreservationReport.IsPreserved) {
            throw new InvalidOperationException("Optimization preservation verification failed; no artifact will be published.");
        }
        byte[] output = optimization.Bytes;
        PdfHealthSnapshot after = CreateHealthSnapshot(output, request.OutputPdfLoadOptions, cancellationToken);
        var metrics = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["originalBytes"] = Text(optimization.OriginalLengthBytes),
            ["candidateBytes"] = Text(optimization.CandidateLengthBytes),
            ["returnedBytes"] = Text(optimization.OptimizedLengthBytes),
            ["savedBytes"] = Text(optimization.SavedBytes),
            ["actions"] = Text(optimization.ActionCount),
            ["returnedOriginal"] = optimization.ReturnedOriginal.ToString()
        };
        bool imagesReduced = optimization.ImageDpi.HasValue;
        if (imagesReduced) {
            metrics["imageDpi"] = Text(optimization.ImageDpi!.Value);
            metrics["imageJpegQuality"] = Text(optimization.ImageJpegQuality!.Value);
        }
        if (optimization.TargetSizeReached is bool reached) metrics["targetSizeReached"] = reached.ToString();
        diagnostics.Add(WorkflowDiagnostics.Create(
            imagesReduced ? "ImageCompression" : "LosslessOptimization",
            optimization.ReturnedOriginal
                ? "The optimized candidate was not smaller, so the original bytes were retained."
                : imagesReduced
                    ? $"Compressed images to at most {optimization.ImageDpi} DPI and JPEG quality {optimization.ImageJpegQuality}."
                    : $"Applied {optimization.ActionCount:N0} deterministic lossless optimization actions.",
            stage: "optimize",
            details: metrics));
        if (optimization.TargetSizeReached == false) {
            diagnostics.Add(WorkflowDiagnostics.Create(
                "TargetSizeNotReached",
                $"The smallest readable result is {optimization.OptimizedLengthBytes:N0} bytes, which is more than the {options.TargetSizeBytes:N0} bytes requested.",
                OfficeDiagnosticSeverity.Warning,
                stage: "optimize",
                details: metrics));
        }
        var report = new PdfHealthReport(
            OfficeWorkflowOperation.Optimize,
            before,
            after,
            optimization.ReturnedOriginal
                ? "The original was already the smaller artifact."
                : (imagesReduced ? "Compressing images" : "Lossless optimization") + $" saved {optimization.SavedBytes:N0} bytes.",
            optimization.PreservationReport.IsPreserved,
            metrics);
        return new OperationArtifact(output, report.Summary, report);

        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
    }
}
