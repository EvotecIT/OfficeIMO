using OfficeIMO.Drawing;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static OfficeRasterDecodeInfo? FindCodecUnavailable(Exception exception) {
        for (Exception? current = exception; current != null; current = current.InnerException) {
            if (current is OfficeRasterDecodeException decoded &&
                decoded.DecodeInfo.CodecUnavailableReason != OfficeRasterCodecUnavailableReason.None)
                return decoded.DecodeInfo;
        }
        return null;
    }

    private static void AddImageCodecDiagnostic(Exception exception, ICollection<OfficeDiagnostic> diagnostics,
        WorkflowFailureStage stage) {
        OfficeRasterDecodeInfo? info = FindCodecUnavailable(exception);
        if (info == null || diagnostics.Any(item => item.Code == info.DiagnosticCode)) return;
        diagnostics.Add(WorkflowDiagnostics.Create(
            info.DiagnosticCode!, info.Diagnostic ?? exception.Message, OfficeDiagnosticSeverity.Error,
            GetDiagnosticStage(stage), new Dictionary<string, string>(StringComparer.Ordinal) {
                ["reason"] = info.CodecUnavailableReason.ToString(),
                ["format"] = info.Format.ToString()
            }, format: info.Format.ToString(), lossKind: OfficeConversionLossKind.Failure));
    }
}
