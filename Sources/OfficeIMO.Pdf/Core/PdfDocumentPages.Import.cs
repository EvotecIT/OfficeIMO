#pragma warning disable RS0026 // Each source type has one overload; the selector and options stay optional.

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocumentPages {


    private PdfDocument Append(byte[] sourcePdf, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) =>
        Import(sourcePdf, ImportPlacement.Append, insertBeforePageNumber: null, sourcePageNumbers: Array.Empty<int>(), importOptions, targetReadOptions);

    private PdfDocument Append(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return Import(sourcePdf, ImportPlacement.Append, insertBeforePageNumber: null, GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default), importOptions, targetReadOptions);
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



    private PdfDocument Prepend(byte[] sourcePdf, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) =>
        Import(sourcePdf, ImportPlacement.Prepend, insertBeforePageNumber: null, sourcePageNumbers: Array.Empty<int>(), importOptions, targetReadOptions);

    private PdfDocument Prepend(byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return Import(sourcePdf, ImportPlacement.Prepend, insertBeforePageNumber: null, GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default), importOptions, targetReadOptions);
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



    private PdfDocument Insert(int insertBeforePageNumber, byte[] sourcePdf, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) =>
        Import(sourcePdf, ImportPlacement.Insert, insertBeforePageNumber, Array.Empty<int>(), importOptions, targetReadOptions);

    private PdfDocument Insert(int insertBeforePageNumber, byte[] sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        return Import(sourcePdf, ImportPlacement.Insert, insertBeforePageNumber, GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default), importOptions, targetReadOptions);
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

    /// <summary>Appends the selected pages of another loaded or generated PDF to the end of this document.</summary>
    /// <param name="sourceDocument">The PDF to copy pages from; it is not changed.</param>
    /// <param name="sourceSelector">One-based source pages, in the order they are appended.</param>
    /// <param name="importOptions">Source read settings and what to carry over with the pages.</param>
    /// <param name="cancellationToken">Cancels the edit before this document changes.</param>
    /// <remarks>To append whole documents use <see cref="PdfDocument.Append(PdfDocument, PdfMergeOptions?, CancellationToken)"/>.</remarks>
    public void Append(PdfDocument sourceDocument, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        ImportFrom(sourceDocument, ImportPlacement.Append, null, sourceSelector, importOptions, cancellationToken);
    }

    /// <summary>Appends the selected pages of a PDF held in memory to the end of this document.</summary>
    public void Append(ReadOnlyMemory<byte> sourcePdf, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        ImportFrom(sourcePdf, ImportPlacement.Append, null, sourceSelector, importOptions, cancellationToken);
    }

    /// <summary>Appends the selected pages of a readable PDF stream to the end of this document.</summary>
    public void Append(Stream sourceStream, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        ImportFrom(sourceStream, ImportPlacement.Append, null, sourceSelector, importOptions, cancellationToken);
    }

    /// <summary>Appends the selected pages of a PDF file to the end of this document.</summary>
    public void Append(string sourcePath, OfficePageSelector sourceSelector, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(sourceSelector, nameof(sourceSelector));
        ImportFrom(sourcePath, ImportPlacement.Append, null, sourceSelector, importOptions, cancellationToken);
    }

    /// <summary>Puts pages of another loaded or generated PDF before the first page of this document.</summary>
    /// <param name="sourceDocument">The PDF to copy pages from; it is not changed.</param>
    /// <param name="sourceSelector">One-based source pages in the order they are placed, or null for every page.</param>
    /// <param name="importOptions">Source read settings and what to carry over with the pages.</param>
    /// <param name="cancellationToken">Cancels the edit before this document changes.</param>
    public void Prepend(PdfDocument sourceDocument, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourceDocument, ImportPlacement.Prepend, null, sourceSelector, importOptions, cancellationToken);

    /// <summary>Puts pages of a PDF held in memory before the first page of this document.</summary>
    public void Prepend(ReadOnlyMemory<byte> sourcePdf, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourcePdf, ImportPlacement.Prepend, null, sourceSelector, importOptions, cancellationToken);

    /// <summary>Puts pages of a readable PDF stream before the first page of this document.</summary>
    public void Prepend(Stream sourceStream, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourceStream, ImportPlacement.Prepend, null, sourceSelector, importOptions, cancellationToken);

    /// <summary>Puts pages of a PDF file before the first page of this document.</summary>
    public void Prepend(string sourcePath, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourcePath, ImportPlacement.Prepend, null, sourceSelector, importOptions, cancellationToken);

    /// <summary>Inserts pages of another loaded or generated PDF before a one-based page; use page count + 1 to insert at the end.</summary>
    /// <param name="insertBeforePageNumber">One-based page of this document that the inserted pages go before.</param>
    /// <param name="sourceDocument">The PDF to copy pages from; it is not changed.</param>
    /// <param name="sourceSelector">One-based source pages in the order they are placed, or null for every page.</param>
    /// <param name="importOptions">Source read settings and what to carry over with the pages.</param>
    /// <param name="cancellationToken">Cancels the edit before this document changes.</param>
    public void Insert(int insertBeforePageNumber, PdfDocument sourceDocument, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourceDocument, ImportPlacement.Insert, insertBeforePageNumber, sourceSelector, importOptions, cancellationToken);

    /// <summary>Inserts pages of a PDF held in memory before a one-based page; use page count + 1 to insert at the end.</summary>
    public void Insert(int insertBeforePageNumber, ReadOnlyMemory<byte> sourcePdf, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourcePdf, ImportPlacement.Insert, insertBeforePageNumber, sourceSelector, importOptions, cancellationToken);

    /// <summary>Inserts pages of a readable PDF stream before a one-based page; use page count + 1 to insert at the end.</summary>
    public void Insert(int insertBeforePageNumber, Stream sourceStream, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourceStream, ImportPlacement.Insert, insertBeforePageNumber, sourceSelector, importOptions, cancellationToken);

    /// <summary>Inserts pages of a PDF file before a one-based page; use page count + 1 to insert at the end.</summary>
    public void Insert(int insertBeforePageNumber, string sourcePath, OfficePageSelector? sourceSelector = null, PdfPageImportOptions? importOptions = null, CancellationToken cancellationToken = default) =>
        ImportFrom(sourcePath, ImportPlacement.Insert, insertBeforePageNumber, sourceSelector, importOptions, cancellationToken);

    private void ImportFrom(PdfDocument sourceDocument, ImportPlacement placement, int? insertBeforePageNumber, OfficePageSelector? sourceSelector, PdfPageImportOptions? importOptions, CancellationToken cancellationToken) {
        Guard.NotNull(sourceDocument, nameof(sourceDocument));
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        byte[] sourcePdf = sourceDocument.GetBytesForOperation(importOptions?.CancellationToken ?? default);
        ImportFrom(sourcePdf, placement, insertBeforePageNumber, sourceSelector, ResolveSourceImportOptions(importOptions, sourceDocument.ReadOptions));
    }

    private void ImportFrom(ReadOnlyMemory<byte> sourcePdf, ImportPlacement placement, int? insertBeforePageNumber, OfficePageSelector? sourceSelector, PdfPageImportOptions? importOptions, CancellationToken cancellationToken) {
        if (sourcePdf.IsEmpty) throw new ArgumentException("Source PDF bytes cannot be empty.", nameof(sourcePdf));
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        ImportFrom(PdfDocumentSource.GetWholeArrayOrCopy(sourcePdf), placement, insertBeforePageNumber, sourceSelector, importOptions);
    }

    private void ImportFrom(Stream sourceStream, ImportPlacement placement, int? insertBeforePageNumber, OfficePageSelector? sourceSelector, PdfPageImportOptions? importOptions, CancellationToken cancellationToken) {
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        ImportFrom(ReadSourceStream(sourceStream, importOptions), placement, insertBeforePageNumber, sourceSelector, importOptions);
    }

    private void ImportFrom(string sourcePath, ImportPlacement placement, int? insertBeforePageNumber, OfficePageSelector? sourceSelector, PdfPageImportOptions? importOptions, CancellationToken cancellationToken) {
        Guard.NotNullOrWhiteSpace(sourcePath, nameof(sourcePath));
        importOptions = PdfOperationCancellation.Bind(importOptions, createWhenNull: true, cancellationToken);
        ImportFrom(ReadSourcePath(sourcePath, importOptions), placement, insertBeforePageNumber, sourceSelector, importOptions);
    }

    private void ImportFrom(byte[] sourcePdf, ImportPlacement placement, int? insertBeforePageNumber, OfficePageSelector? sourceSelector, PdfPageImportOptions? importOptions) {
        int[] sourcePages = sourceSelector is null
            ? Array.Empty<int>()
            : GetSelectedSourcePages(sourcePdf, sourceSelector, importOptions?.SourceReadOptions, importOptions?.CancellationToken ?? default);
        _document.Adopt(Import(sourcePdf, placement, insertBeforePageNumber, sourcePages, importOptions, _document.ReadOptions));
    }

    private PdfDocument Import(byte[] sourcePdf, ImportPlacement placement, int? insertBeforePageNumber, int[] sourcePageNumbers, PdfPageImportOptions? importOptions, PdfLoadOptions targetReadOptions) {
        Guard.NotNull(sourcePdf, nameof(sourcePdf));
        Guard.NotNull(sourcePageNumbers, nameof(sourcePageNumbers));

        PdfPageImportOptions effectiveOptions = importOptions is null
            ? new PdfPageImportOptions()
            : (PdfPageImportOptions)((IPdfOperationCancellation)importOptions).CloneForOperation();
        effectiveOptions.UndrawnText = new List<PdfTextEncodingDiagnostic>();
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
            diagnostics: effectiveOptions.UndrawnText.Select(static diagnostic => diagnostic.Message).ToArray(),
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
