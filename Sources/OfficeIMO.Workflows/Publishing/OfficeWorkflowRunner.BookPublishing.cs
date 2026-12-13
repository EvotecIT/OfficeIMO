using OfficeIMO.Epub;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static (byte[] Bytes, bool HasLoss) ExportBookProject(byte[] input, long maximumOutputBytes,
        OfficeConversionOptions? conversion, List<OfficeWorkflowDiagnostic> diagnostics, CancellationToken token) {
        BookProject project = BookProject.LoadProject(input, token);
        EpubSaveOptions save = conversion?.EpubSave?.Clone() ?? new EpubSaveOptions();
        save.MaxOutputBytes = Math.Min(maximumOutputBytes, save.MaxOutputBytes);
        EpubWriteResult result = project.Export(save, token);
        bool hasLoss = false;
        foreach (OfficeDiagnostic finding in project.ImportDiagnostics.Concat(result.Report.Diagnostics)) {
            token.ThrowIfCancellationRequested();
            hasLoss |= finding.LossKind != OfficeConversionLossKind.None;
            var details = new Dictionary<string, string> {
                ["source"] = finding.Format ?? string.Empty, ["lossKind"] = finding.LossKind.ToString(),
                ["importLossAcknowledged"] = project.ImportLossAcknowledged.ToString()
            };
            if (finding.Location != null) details["location"] = finding.Location;
            diagnostics.Add(new OfficeWorkflowDiagnostic(finding.Code, finding.Message,
                finding.LossKind == OfficeConversionLossKind.None ? OfficeWorkflowDiagnosticSeverity.Information : OfficeWorkflowDiagnosticSeverity.Warning,
                "book-export", details));
        }
        return (result.Bytes, hasLoss);
    }
}
