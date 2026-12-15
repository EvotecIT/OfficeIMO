#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    /// <summary>Attempts metadata updating through the planner-selected path; requested cancellation propagates to the caller.</summary>
    internal PdfOperationResult<PdfDocument> UpdateMetadataResult(CancellationToken cancellationToken, string? title = null,
        string? author = null, string? subject = null, string? keywords = null, PdfLoadOptions? options = null) =>
        TryMutationOperation("Update metadata", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.UpdateMetadata,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? AppendMetadataRevision(title, author, subject, keywords, options ?? ReadOptions, cancellationToken: cancellationToken)
                : UpdateMetadata(title, author, subject, keywords, options ?? ReadOptions, cancellationToken),
            options: options, cancellationToken: cancellationToken);

    /// <summary>Attempts metadata replacement with cancellation through planning, full rewriting and output adoption.</summary>
    internal PdfOperationResult<PdfDocument> ReplaceMetadataResult(PdfDocumentProperties metadata, CancellationToken cancellationToken,
        PdfLoadOptions? options = null) {
        Guard.NotNull(metadata, nameof(metadata));
        return TryMutationOperation("Replace metadata", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.UpdateMetadata,
            _ => ReplaceMetadata(metadata, options ?? ReadOptions, cancellationToken), options: options,
            executionPreference: PdfMutationExecutionPreference.RequireFullRewrite, cancellationToken: cancellationToken);
    }

    /// <summary>Attempts Info/XMP synchronization with cancellation across the planner-selected rewrite or append-only path.</summary>
    internal PdfOperationResult<PdfDocument> SynchronizeMetadataResult(CancellationToken cancellationToken, string? title = null,
        string? author = null, string? subject = null, string? keywords = null, bool createXmpMetadata = true,
        PdfLoadOptions? options = null) =>
        TryMutationOperation("Synchronize Info and XMP metadata", PdfPreflightCapability.ManipulatePages,
            PdfMutationOperation.SynchronizeMetadata,
            mode => mode == PdfMutationExecutionMode.AppendOnly
                ? ApplyMutation(input => PdfIncrementalUpdater.SynchronizeMetadata(input, title, author, subject, keywords,
                    options ?? ReadOptions, createXmpMetadata, cancellationToken), options ?? ReadOptions, cancellationToken: cancellationToken)
                : SynchronizeMetadata(title, author, subject, keywords, createXmpMetadata, options ?? ReadOptions, cancellationToken),
            options: options, cancellationToken: cancellationToken);

    /// <summary>Attempts a metadata-only incremental revision; requested cancellation propagates without changing the source.</summary>
    internal PdfOperationResult<PdfDocument> AppendMetadataRevisionResult(CancellationToken cancellationToken, string? title = null,
        string? author = null, string? subject = null, string? keywords = null, PdfLoadOptions? options = null,
        bool createXmpMetadata = false) =>
        TryMutationOperation("Append metadata revision", PdfPreflightCapability.AppendMetadataRevision,
            PdfMutationOperation.UpdateMetadata,
            _ => AppendMetadataRevision(title, author, subject, keywords, options ?? ReadOptions, createXmpMetadata, cancellationToken),
            options: options, executionPreference: PdfMutationExecutionPreference.RequireAppendOnly, cancellationToken: cancellationToken);
}
