using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Tool.Agent;

internal sealed partial class OfficeImoAgentService {
    internal Task<AgentPdfWorkflowResult> AddPdfPageNumbersAsync(string path, string outputPath, PdfPageNumberSettings numbers,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("page-numbers", OfficeWorkflowOperation.AddPageNumbers, path, outputPath, settings, maxOutputCharacters, request => {
            request.PageNumbers = numbers.ToOptions();
            request.PageSelector = settings.Selector();
        }, cancellationToken);

    internal Task<AgentPdfWorkflowResult> AddPdfWatermarkAsync(string path, string outputPath, PdfWatermarkSettings watermark,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("watermark", OfficeWorkflowOperation.AddWatermark, path, outputPath, settings, maxOutputCharacters,
            request => request.Watermark = watermark.ToOptions(settings.Selector()), cancellationToken);

    internal Task<AgentPdfWorkflowResult> CropPdfAsync(string path, string outputPath, PdfCropSettings crop,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("crop", OfficeWorkflowOperation.CropPages, path, outputPath, settings, maxOutputCharacters,
            request => request.PageCrop = crop.ToEdit(settings.Selector()), cancellationToken);

    internal Task<AgentPdfWorkflowResult> ProtectPdfAsync(string path, string outputPath, PdfProtectionSettings protection,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("protect", OfficeWorkflowOperation.ProtectPdf, path, outputPath, settings, maxOutputCharacters, request => {
            request.OutputEncryption = protection.ToOptions(PdfPassword);
            request.PdfOwnerPassword = request.PdfPassword;
        }, cancellationToken);

    internal Task<AgentPdfWorkflowResult> RepairPdfAsync(string path, string outputPath,
        PdfWorkflowSettings settings, int maxOutputCharacters = 4000, CancellationToken cancellationToken = default) =>
        EditPdfAsync("repair", OfficeWorkflowOperation.Repair, path, outputPath, settings, maxOutputCharacters, static _ => { }, cancellationToken);

    /// <summary>Reports whether a repair would help and can be written. Nothing is written.</summary>
    internal Task<AgentPdfWorkflowResult> PlanPdfRepairAsync(string path, PdfWorkflowSettings settings, int maxOutputCharacters = 4000,
        CancellationToken cancellationToken = default) =>
        EditPdfAsync("repair-plan", OfficeWorkflowOperation.RepairPlan, path, null, settings, maxOutputCharacters, static _ => { }, cancellationToken);

    private async Task<AgentPdfWorkflowResult> EditPdfAsync(string operation, OfficeWorkflowOperation kind, string path, string? outputPath,
        PdfWorkflowSettings settings, int maxOutputCharacters, Action<OfficeWorkflowRequest> configure,
        CancellationToken cancellationToken) {
        settings.Validate();
        maxOutputCharacters = ValidateOutputBudget(maxOutputCharacters);
        string input = ResolvePdfInput(path);
        var request = new OfficeWorkflowRequest {
            Operation = kind, InputPath = input, InputStream = PdfInput(input), PdfPassword = PdfPassword(settings),
            OutputPath = outputPath is null ? null : PreparePdfOutput(outputPath, [input], isDirectory: false, settings.Overwrite, operation, maxOutputCharacters),
            FileConflict = settings.FileConflict, Limits = settings.Limits(), PublicationGuard = new PdfRootPublicationGuard(_pathPolicy, [input])
        };
        configure(request);
        OfficeWorkflowResult result = await new OfficeWorkflowRunner().RunAsync(request, cancellationToken: cancellationToken).ConfigureAwait(false);
        return PdfResult(operation, result.Status, result.FailureKind, result.OutputPath, result.OutputBytes,
            result.OutputPath is null ? [] : [new AgentPdfArtifact { Path = result.OutputPath, SizeBytes = result.OutputBytes }],
            result.Diagnostics, maxOutputCharacters, summary: Explain(result));
    }

    /// <summary>The outcome in words. Unexpected failures can quote the document, so only refusals carry their reason.</summary>
    private static string? Explain(OfficeWorkflowResult result) {
        if (result.Succeeded) return result.Summary;
        OfficeDiagnostic? failure = result.Diagnostics.LastOrDefault(item => item.Code == "WorkflowFailed");
        string? type = null;
        failure?.Details.TryGetValue("exceptionType", out type);
        if (result.Operation == OfficeWorkflowOperation.Repair && type == nameof(InvalidOperationException))
            return "This PDF has no damage that can be repaired safely. The repair plan says which it is. Nothing was written.";
        if (result.Operation == OfficeWorkflowOperation.ProtectPdf && type == nameof(PdfMutationBlockedException) &&
            failure!.Message.Contains("OwnerAuthorizationRequired", StringComparison.Ordinal))
            return "Changing the protection of this PDF needs its owner password. Nothing was written.";
        return type is nameof(NotSupportedException) or nameof(ArgumentException) or nameof(OfficePasswordException) ? failure!.Message : null;
    }
}
