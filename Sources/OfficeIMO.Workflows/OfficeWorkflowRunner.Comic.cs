using OfficeIMO.Core.Internal;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static OperationArtifact ConvertDiskBackedComic(ValidatedRequest request,
        List<OfficeWorkflowDiagnostic> diagnostics, CancellationToken token) {
        using var source = OfficeWorkflowInputReader.OpenLocalRead(request.InputPath);
        var output = new OfficeBoundedTemporaryStream(request.Limits.MaximumOutputBytes);
        try {
            var evidence = ConvertTier1(request, source, output, token);
            AddConversionDiagnostics(evidence, diagnostics);
            OfficeWorkflowRoute route = request.Route!;
            diagnostics.Add(new OfficeWorkflowDiagnostic("RouteContract", route.Description,
                OfficeWorkflowDiagnosticSeverity.Information, "convert", new Dictionary<string, string>(StringComparer.Ordinal) {
                    ["route"] = route.Id, ["engine"] = route.Engine, ["fidelity"] = route.Fidelity,
                    ["supportLevel"] = route.SupportLevel, ["knownLimitations"] = route.KnownLimitations
                }));
            string summary = evidence.HasLoss
                ? route.Label + " completed with fidelity warnings; review the structured diagnostics."
                : route.Label + " completed and the output reopened successfully.";
            return new OperationArtifact(null, summary, null, ConversionEvidence: evidence, OutputStream: output);
        } catch {
            output.Dispose();
            throw;
        }
    }
}
