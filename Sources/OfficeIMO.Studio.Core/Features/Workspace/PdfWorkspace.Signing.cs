using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Studio.Features.Workspace;

/// <summary>What a signature will do before it is made: the page it shows on, when it is visible, and the lock its field brings along.</summary>
internal sealed record PdfSignaturePreview(byte[]? Image, PdfSignatureFieldLockInfo? Lock);

internal sealed partial class PdfWorkspace {
    internal Task<PdfSignaturePreview> PreviewSignatureAsync(PdfExternalSignatureOptions options, CancellationToken token) {
        ThrowIfDisposed();
        var document = CreateDocumentSnapshot();
        return RunCancellableCpuWorkAsync(() => {
            byte[] prepared = document.Security.PrepareExternalSignature(options, cancellationToken: token).PreparedPdf;
            token.ThrowIfCancellationRequested();
            var candidate = PdfDocument.Load(prepared, _readOptions);
            var info = candidate.InspectForViewing(cancellationToken: token);
            var fieldLock = info.Security.Signatures.Single(signature => signature.FieldName == options.FieldName).FieldLock;
            if (options.VisibleAppearance is not { } appearance) return new PdfSignaturePreview(null, fieldLock);
            // A field that the document already has keeps its own place, which can be on another page than the one asked for.
            int pageNumber = candidate.Forms.GetForInteraction().Fields.Single(field => field.Name == options.FieldName).Widgets[0].PageNumber ?? appearance.PageNumber;
            var page = info.Pages[pageNumber - 1];
            var rendered = RenderPreviewPage(candidate, pageNumber,
                Math.Min(1D, 700D / Math.Max(page.Width, page.Height)), token);
            if (!rendered.Succeeded || rendered.Bytes is null) throw new InvalidOperationException(string.Join(Environment.NewLine, rendered.Diagnostics));
            return new PdfSignaturePreview(rendered.Bytes, fieldLock);
        }, token);
    }

    internal async Task<OfficeWorkflowResult> SaveSignedCopyAsync(string destinationPath, IPdfExternalSigner signer,
        PdfExternalSignatureOptions options, IPdfSignatureCryptographyProvider verifier, CancellationToken token,
        IProgress<PdfWorkspaceProgress>? progress = null, OfficeWorkflowStreamOutput? outputStream = null,
        IOfficePublicationGuard? publicationGuard = null) {
        ThrowIfDisposed();
        if (!CanSign) throw new InvalidOperationException("This document's security policy prevents signing.");
        string destination = ValidateExportDestination(destinationPath);
        if (_storage.UsesProviderPublication(destination) && outputStream is null)
            throw new InvalidOperationException("Provider signing output requires a confirmed destination and a recovery store.");
        byte[] snapshot = CopyBytes(); long revision = Revision; string source = Path;
        // The fluent owner captures all signature and appearance settings before the destination check can await.
        var request = OfficeWorkflow.SignPdf("urn:officeimo:workspace:" + Guid.NewGuid().ToString("N"), signer, options, verifier)
            .PdfPassword(_readOptions.Password).To(destination).OnConflict(OfficeFileConflictPolicy.Replace).Build();
        request.InputStream = new("workspace.pdf", _ => Task.FromResult<Stream>(new MemoryStream(snapshot, false)));
        request.OutputStream = outputStream;
        request.PublicationGuard = new WorkspaceOutputPublicationGuard(this, source, revision, publicationGuard);
        await VerifyOutputDestinationAsync(destination, token).ConfigureAwait(false);
        return await RunNonDetachableCpuWorkAsync(() => new OfficeWorkflowRunner()
            .RunAsync(request, new WorkspaceOutputProgress(progress), token).GetAwaiter().GetResult(), token).ConfigureAwait(false);
    }
}
