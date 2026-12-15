using OfficeIMO.Epub;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static (byte[] Bytes, bool HasLoss) ExportBookProject(byte[] input, long maximumOutputBytes,
        OfficeConversionOptions? conversion, List<OfficeDiagnostic> diagnostics, CancellationToken token) {
        BookProject project = BookProject.LoadProject(input, token);
        EpubSaveOptions save = conversion?.EpubSave?.Clone() ?? new EpubSaveOptions();
        save.MaxOutputBytes = Math.Min(maximumOutputBytes, save.MaxOutputBytes);
        EpubWriteResult result = project.WriteEpub(save, token);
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
