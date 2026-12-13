namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    internal static OfficeWorkflowFailureKind ClassifyFailure(Exception exception, WorkflowFailureStage stage) {
        if (FindCodecUnavailable(exception) != null) return OfficeWorkflowFailureKind.UnsupportedInput;
        if (stage == WorkflowFailureStage.Output ||
            OfficeWorkflowOutputLimitErrors.IsOutputLimitExceeded(exception) ||
            OfficeIMO.Core.Internal.OfficeOutputLimit.Is(exception) ||
            OfficeIMO.Provenance.OfficeProvenanceLimitException.IsOutput(exception) ||
            OfficeIMO.Pdf.PdfOutputLimitErrors.IsOutputLimitExceeded(exception)) {
            return OfficeWorkflowFailureKind.OutputFailed;
        }
        if (exception is FileNotFoundException or DirectoryNotFoundException) {
            return OfficeWorkflowFailureKind.InputNotFound;
        }
        if (stage == WorkflowFailureStage.Input && exception is IOException or UnauthorizedAccessException && !OfficeIMO.Core.Internal.OfficeContentLimit.Is(exception)) {
            return OfficeWorkflowFailureKind.UnsupportedInput;
        }
        if (OfficeIMO.Provenance.OfficeProvenanceProviderContractException.Is(exception)) {
            return OfficeWorkflowFailureKind.OperationFailed;
        }
        if (exception is NotSupportedException or InvalidDataException or OfficeIMO.Pdf.PdfAConversionException) {
            return OfficeWorkflowFailureKind.UnsupportedInput;
        }
        if (stage == WorkflowFailureStage.Validation || exception is ArgumentException) {
            return OfficeWorkflowFailureKind.ValidationFailed;
        }
        return OfficeWorkflowFailureKind.OperationFailed;
    }

    internal static string GetDiagnosticStage(WorkflowFailureStage stage) => stage switch {
        WorkflowFailureStage.Validation => "validate",
        WorkflowFailureStage.Input => "input",
        WorkflowFailureStage.Snapshot => "snapshot",
        WorkflowFailureStage.Output => "output",
        WorkflowFailureStage.Operation => "execute",
        _ => "execute"
    };

    internal enum WorkflowFailureStage {
        Validation,
        Input,
        Snapshot,
        Output,
        Operation
    }
}
