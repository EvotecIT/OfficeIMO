#pragma warning disable RS0026 // Existing optional-parameter overload families keep their shape.

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentPages {
    /// <summary>
    /// Appends all pages from another loaded or generated PDF to this document.
    /// </summary>
    public PdfDocument Append(PdfDocument sourceDocument, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        return Append(
            sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default),
            ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Appends the selected pages from another loaded or generated PDF to this document.
    /// </summary>
    public PdfDocument Append(PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        return Append(
            sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default),
            sourceSelector,
            ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Appends all pages from source PDF bytes to this document.
    /// </summary>
    public PdfDocument Append(byte[] sourcePdf, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Append(sourcePdf, importOptions, _document.ReadOptions);
    }

    private PdfDocument Append(byte[] sourcePdf, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) =>
        Import(sourcePdf, ImportPlacement.Append, insertBeforePageNumber: null, sourcePageNumbers: Array.Empty<int>(), importOptions, targetReadOptions);

    /// <summary>
    /// Appends the selected pages from source PDF bytes to this document.
    /// </summary>
    public PdfDocument Append(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Append(sourcePdf, sourceSelector, importOptions, _document.ReadOptions);
    }

    private PdfDocument Append(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return Import(sourcePdf, ImportPlacement.Append, insertBeforePageNumber: null, GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default), importOptions, targetReadOptions);
    }

    /// <summary>
    /// Appends all pages from a readable source PDF stream to this document.
    /// </summary>
    public PdfDocument Append(Stream sourceStream, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Append(ReadSourceStream(sourceStream, importOptions), importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Appends the selected pages from a readable source PDF stream to this document.
    /// </summary>
    public PdfDocument Append(Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Append(ReadSourceStream(sourceStream, importOptions), sourceSelector, importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Appends all pages from a source PDF file to this document.
    /// </summary>
    public PdfDocument Append(string sourcePath, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return Append(ReadSourcePath(sourcePath, importOptions), importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Appends the selected pages from a source PDF file to this document.
    /// </summary>
    public PdfDocument Append(string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return Append(ReadSourcePath(sourcePath, importOptions), sourceSelector, importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to append pages from another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(PdfDocument sourceDocument, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        PdfPageImportOptions effectiveImportOptions = ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions);
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default), effectiveImportOptions, options ?? _document.ReadOptions), options, cancellationToken: effectiveImportOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to append selected pages from another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        PdfPageImportOptions effectiveImportOptions = ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions);
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default), sourceSelector, effectiveImportOptions, options ?? _document.ReadOptions), options, cancellationToken: effectiveImportOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to append source PDF bytes, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(byte[] sourcePdf, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(sourcePdf, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to append selected pages from source PDF bytes, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(sourcePdf, sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to append a readable source PDF stream, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(Stream sourceStream, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(ReadSourceStream(sourceStream, importOptions), importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to append selected pages from a readable source PDF stream, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(ReadSourceStream(sourceStream, importOptions), sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to append a source PDF file, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(string sourcePath, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(ReadSourcePath(sourcePath, importOptions), importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to append selected pages from a source PDF file, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> AppendResult(string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Append pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Append(ReadSourcePath(sourcePath, importOptions), sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Prepends all pages from another loaded or generated PDF before this document.
    /// </summary>
    public PdfDocument Prepend(PdfDocument sourceDocument, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        return Prepend(
            sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default),
            ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Prepends the selected pages from another loaded or generated PDF before this document.
    /// </summary>
    public PdfDocument Prepend(PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        return Prepend(
            sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default),
            sourceSelector,
            ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Prepends all pages from source PDF bytes before this document.
    /// </summary>
    public PdfDocument Prepend(byte[] sourcePdf, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Prepend(sourcePdf, importOptions, _document.ReadOptions);
    }

    private PdfDocument Prepend(byte[] sourcePdf, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) =>
        Import(sourcePdf, ImportPlacement.Prepend, insertBeforePageNumber: null, sourcePageNumbers: Array.Empty<int>(), importOptions, targetReadOptions);

    /// <summary>
    /// Prepends the selected pages from source PDF bytes before this document.
    /// </summary>
    public PdfDocument Prepend(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Prepend(sourcePdf, sourceSelector, importOptions, _document.ReadOptions);
    }

    private PdfDocument Prepend(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return Import(sourcePdf, ImportPlacement.Prepend, insertBeforePageNumber: null, GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default), importOptions, targetReadOptions);
    }

    /// <summary>
    /// Prepends all pages from a readable source PDF stream before this document.
    /// </summary>
    public PdfDocument Prepend(Stream sourceStream, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Prepend(ReadSourceStream(sourceStream, importOptions), importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Prepends the selected pages from a readable source PDF stream before this document.
    /// </summary>
    public PdfDocument Prepend(Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Prepend(ReadSourceStream(sourceStream, importOptions), sourceSelector, importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Prepends all pages from a source PDF file before this document.
    /// </summary>
    public PdfDocument Prepend(string sourcePath, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return Prepend(ReadSourcePath(sourcePath, importOptions), importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Prepends the selected pages from a source PDF file before this document.
    /// </summary>
    public PdfDocument Prepend(string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return Prepend(ReadSourcePath(sourcePath, importOptions), sourceSelector, importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to prepend pages from another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(PdfDocument sourceDocument, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        PdfPageImportOptions effectiveImportOptions = ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions);
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default), effectiveImportOptions, options ?? _document.ReadOptions), options, cancellationToken: effectiveImportOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to prepend selected pages from another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        PdfPageImportOptions effectiveImportOptions = ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions);
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default), sourceSelector, effectiveImportOptions, options ?? _document.ReadOptions), options, cancellationToken: effectiveImportOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to prepend source PDF bytes, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(byte[] sourcePdf, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(sourcePdf, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to prepend selected pages from source PDF bytes, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(sourcePdf, sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to prepend a readable source PDF stream, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(Stream sourceStream, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(ReadSourceStream(sourceStream, importOptions), importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to prepend selected pages from a readable source PDF stream, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(ReadSourceStream(sourceStream, importOptions), sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to prepend a source PDF file, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(string sourcePath, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(ReadSourcePath(sourcePath, importOptions), importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to prepend selected pages from a source PDF file, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> PrependResult(string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Prepend pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Prepend(ReadSourcePath(sourcePath, importOptions), sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Inserts all pages from another loaded or generated PDF before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, PdfDocument sourceDocument, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        return Insert(
            insertBeforePageNumber,
            sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default),
            ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Inserts the selected pages from another loaded or generated PDF before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        return Insert(
            insertBeforePageNumber,
            sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default),
            sourceSelector,
            ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions), cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Inserts all pages from source PDF bytes before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, byte[] sourcePdf, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Insert(insertBeforePageNumber, sourcePdf, importOptions, _document.ReadOptions);
    }

    private PdfDocument Insert(int insertBeforePageNumber, byte[] sourcePdf, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) =>
        Import(sourcePdf, ImportPlacement.Insert, insertBeforePageNumber, Array.Empty<int>(), importOptions, targetReadOptions);

    /// <summary>
    /// Inserts the selected pages from source PDF bytes before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Insert(insertBeforePageNumber, sourcePdf, sourceSelector, importOptions, _document.ReadOptions);
    }

    private PdfDocument Insert(int insertBeforePageNumber, byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return Import(sourcePdf, ImportPlacement.Insert, insertBeforePageNumber, GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default), importOptions, targetReadOptions);
    }

    /// <summary>
    /// Inserts all pages from a readable source PDF stream before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, Stream sourceStream, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Insert(insertBeforePageNumber, ReadSourceStream(sourceStream, importOptions), importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Inserts the selected pages from a readable source PDF stream before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        return Insert(insertBeforePageNumber, ReadSourceStream(sourceStream, importOptions), sourceSelector, importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Inserts all pages from a source PDF file before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, string sourcePath, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return Insert(insertBeforePageNumber, ReadSourcePath(sourcePath, importOptions), importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Inserts the selected pages from a source PDF file before the supplied one-based page number.
    /// Use target page count + 1 to insert at the end.
    /// </summary>
    public PdfDocument Insert(int insertBeforePageNumber, string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, System.Threading.CancellationToken cancellationToken = default) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return Insert(insertBeforePageNumber, ReadSourcePath(sourcePath, importOptions), sourceSelector, importOptions, cancellationToken: cancellationToken);
    }

    /// <summary>
    /// Attempts to insert pages from another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, PdfDocument sourceDocument, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        PdfPageImportOptions effectiveImportOptions = ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions);
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default), effectiveImportOptions, options ?? _document.ReadOptions), options, cancellationToken: effectiveImportOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to insert selected pages from another loaded or generated PDF, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        PdfPageImportOptions effectiveImportOptions = ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions);
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default), sourceSelector, effectiveImportOptions, options ?? _document.ReadOptions), options, cancellationToken: effectiveImportOptions.CancellationToken);
    }

    /// <summary>
    /// Attempts to insert source PDF bytes before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, byte[] sourcePdf, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, sourcePdf, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to insert selected pages from source PDF bytes before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, sourcePdf, sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to insert a readable source PDF stream before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, Stream sourceStream, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, ReadSourceStream(sourceStream, importOptions), importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to insert selected pages from a readable source PDF stream before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, ReadSourceStream(sourceStream, importOptions), sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to insert a source PDF file before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, string sourcePath, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, ReadSourcePath(sourcePath, importOptions), importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    /// <summary>
    /// Attempts to insert selected pages from a source PDF file before the supplied one-based page number, returning diagnostics when blocked or failed.
    /// </summary>
    internal PdfOperationResult<PdfDocument> InsertResult(int insertBeforePageNumber, string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, PdfLoadOptions? options = null) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return _document.TryMutationOperation("Insert pages", PdfPreflightCapability.ManipulatePages, PdfMutationOperation.ImportPages, () => Insert(insertBeforePageNumber, ReadSourcePath(sourcePath, importOptions), sourceSelector, importOptions, options ?? _document.ReadOptions), options, cancellationToken: importOptions?.CancellationToken ?? default);
    }

    private PdfDocument Import(byte[] sourcePdf, ImportPlacement placement, int? insertBeforePageNumber, int[] sourcePageNumbers, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        Guard.NotNull(sourcePageNumbers, nameof(sourcePageNumbers));

        PdfPageImportOptions effectiveOptions = importOptions ?? new PdfPageImportOptions();
        CancellationToken cancellationToken = effectiveOptions.CancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        byte[] targetPdf = _document.GetBytesForOperation(cancellationToken);
        byte[] imported = placement switch {
            ImportPlacement.Append => PdfPageImporter.AppendPages(effectiveOptions, targetPdf, sourcePdf, targetReadOptions, sourcePageNumbers),
            ImportPlacement.Prepend => PdfPageImporter.PrependPages(effectiveOptions, targetPdf, sourcePdf, targetReadOptions, sourcePageNumbers),
            ImportPlacement.Insert => PdfPageImporter.InsertPages(effectiveOptions, targetPdf, sourcePdf, insertBeforePageNumber!.Value, targetReadOptions, sourcePageNumbers),
            _ => throw new ArgumentOutOfRangeException(nameof(placement), placement, "Unsupported page import placement.")
        };

        return _document.WithBytes(
            targetPdf,
            imported,
            readOptions: targetReadOptions,
            operationName: placement.ToString(),
            cancellationToken: cancellationToken);
    }

    private static int[] GetSelectedSourcePages(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfLoadOptions? sourceReadOptions, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        int pageCount = PdfReadDocument.Open(sourcePdf, sourceReadOptions, cancellationToken).Pages.Count;
        return sourceSelector.Resolve(pageCount).ToArray();
    }

    private static PdfPageImportOptions ResolveSourceImportOptions(PdfPageImportOptions? importOptions, PdfLoadOptions sourceReadOptions) {
        Guard.NotNull(sourceReadOptions, nameof(sourceReadOptions));
        return new PdfPageImportOptions {
            FlattenVisualAnnotations = importOptions?.FlattenVisualAnnotations ?? false,
            CancellationToken = importOptions?.CancellationToken ?? default,
            SourceReadOptions = importOptions?.SourceReadOptions ?? sourceReadOptions
        };
    }

    private static byte[] ReadSourcePath(string sourcePath, PdfPageImportOptions? importOptions) =>
        PdfDocumentSource.FromPath(sourcePath, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default).Bytes;

    private static byte[] ReadSourceStream(Stream sourceStream, PdfPageImportOptions? importOptions) {
        Guard.NotNull(sourceStream, nameof(sourceStream));
        if (!sourceStream.CanRead) {
            throw new ArgumentException("Stream must be readable.", nameof(sourceStream));
        }

        return PdfDocumentSource.FromRemainingStream(sourceStream, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default).Bytes;
    }

    private enum ImportPlacement {
        Append,
        Prepend,
        Insert
    }
}
