using System.Globalization;
using OfficeIMO.Pdf;

namespace OfficeIMO.Workflows;

public sealed partial class OfficeWorkflowRunner {
    private static bool IsPageEdit(OfficeWorkflowOperation operation) =>
        operation is OfficeWorkflowOperation.AddPageNumbers or OfficeWorkflowOperation.AddWatermark or OfficeWorkflowOperation.CropPages;

    private static void ValidatePageEdit(OfficeWorkflowRequest request) {
        if ((request.Operation == OfficeWorkflowOperation.AddPageNumbers) != (request.PageNumbers is not null))
            throw new ArgumentException("AddPageNumbers requires page number settings; other operations cannot accept them.", nameof(request));
        if ((request.Operation == OfficeWorkflowOperation.AddWatermark) != (request.Watermark is not null))
            throw new ArgumentException("AddWatermark requires watermark settings; other operations cannot accept them.", nameof(request));
        if ((request.Operation == OfficeWorkflowOperation.CropPages) != (request.PageCrop is not null))
            throw new ArgumentException("CropPages requires crop margins; other operations cannot accept them.", nameof(request));
        if (request.PageSelector is not null && request.Operation is (OfficeWorkflowOperation.AddWatermark or OfficeWorkflowOperation.CropPages))
            throw new ArgumentException("Choose the pages in the watermark or crop settings.", nameof(request));
        if (request.PageCrop is { } crop) {
            if (crop.Operation != PdfPageAttributeEdit.Kind.CropMargins)
                throw new ArgumentException("Create the crop with PdfPageAttributeEdit.CropMargins.", nameof(request));
        }
        if (IsPageEdit(request.Operation) && request.OutputProfile != OfficeConversionProfile.Faithful)
            throw new ArgumentException("Page edits support only the Faithful output profile.", nameof(request));
    }

    private static OperationArtifact EditPages(ValidatedRequest request, CancellationToken token) {
        byte[] input = ReadInput(request.InputPath, request.Limits, token);
        PdfHealthSnapshot before = CreateHealthSnapshot(input, request.PdfLoadOptions, token);
        PdfDocument document = PdfDocument.Load(input, request.PdfLoadOptions, token);
        PdfMutationPlan plan = document.PlanMutation(request.Operation == OfficeWorkflowOperation.CropPages
            ? PdfMutationOperation.ModifyPageAttributes : PdfMutationOperation.ModifyPageContent, cancellationToken: token);
        // A crop could be appended behind a signature, but readers report the changed page as a broken signature.
        bool signed = plan.Preflight.Probe.HasSignatures;
        if (signed || !plan.CanExecute) {
            bool denied = plan.Preflight.Probe.Security is { HasEncryption: true, HasOwnerAuthorization: false };
            throw new NotSupportedException(signed
                ? "This PDF has a digital signature, and changing its pages would break it. Nothing was changed."
                : denied ? "This PDF doesn't allow its pages to be changed. To continue, decrypt a copy with its owner password."
                : "The pages of this PDF can't be changed safely. Nothing was changed.", new PdfMutationBlockedException(plan));
        }
        string summary;
        switch (request.Operation) {
            case OfficeWorkflowOperation.AddPageNumbers:
                double size = PdfPageText.AddPageNumbers(document, request.PageNumbers!, request.PageSelector, token);
                summary = "Page numbers added." + (size < request.PageNumbers!.FontSize
                    ? $" The text is {size.ToString("0.#", CultureInfo.InvariantCulture)} points high, so that it fits on one line." : string.Empty);
                break;
            case OfficeWorkflowOperation.AddWatermark:
                PdfPageText.AddWatermark(document, request.Watermark!, token);
                summary = "Watermark added.";
                break;
            default:
                document.Pages.ApplyAttributes([request.PageCrop!], token);
                summary = "Pages cropped. The content outside the crop is hidden, not removed from the file.";
                break;
        }
        token.ThrowIfCancellationRequested();
        byte[] output = document.ToBytes(cancellationToken: token);
        if (output.LongLength > request.Limits.MaxOutputBytes)
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create("The edited PDF exceeds the configured output limit.");
        PdfHealthSnapshot after = CreateHealthSnapshot(output, request.OutputPdfLoadOptions, token);
        bool verified = after.CanRead && after.PageCount == before.PageCount && after.HasEncryption == before.HasEncryption;
        return new OperationArtifact(output, summary, new PdfHealthReport(request.Operation, before, after, summary, verified));
    }
}
