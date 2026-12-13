using OfficeIMO.Epub;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static (byte[] Bytes, bool HasLoss) ExportBookProject(byte[] input, long maximumOutputBytes,
        OfficeConversionOptions? conversion, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        BookProject project = BookProject.LoadProject(input, token);
        EpubWriteResult result = project.Export(new EpubSaveOptions {
            ReaderProfile = conversion?.EpubReaderProfile ?? EpubReaderProfile.Standard,
            GrayscaleImages = conversion?.EpubGrayscale == true,
            MaxOutputBytes = Math.Min(maximumOutputBytes, 128L * 1024 * 1024)
        }, token);
        bool hasLoss = false;
        foreach (OfficeDiagnostic finding in project.ImportDiagnostics.Concat(result.Report.Diagnostics)) {
            token.ThrowIfCancellationRequested();
            hasLoss |= finding.LossKind != OfficeConversionLossKind.None;
            var details = new Dictionary<string, string> {
                ["importLossAcknowledged"] = project.ImportLossAcknowledged.ToString()
            };
            diagnostics.Add(WorkflowDiagnostics.From(finding,
                finding.LossKind == OfficeConversionLossKind.None ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning,
                "book-export", details));
        }
        return (result.Bytes, hasLoss);
    }
}
