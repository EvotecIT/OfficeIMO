using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

/// <summary>
/// Root PDF lifecycle and capability container.
/// Author content through <see cref="Create(System.Action{PdfDocumentScope}, PdfCreateOptions)"/> or <see cref="Compose"/>;
/// use the focused capability properties for reading and existing-document operations.
/// </summary>
/// <example>
/// <code language="csharp">
/// using OfficeIMO.Pdf;
///
/// PdfDocument.Create(pdf => pdf.Content(content => content
///     .H1("OfficeIMO.Pdf")
///     .Paragraph(paragraph => paragraph.AddText("Hello from OfficeIMO."))))
///     .Save("hello.pdf");
/// </code>
/// </example>
public sealed partial class PdfDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Pdf;

    private readonly System.Collections.Generic.List<IPdfBlock> _blocks = new();
    private PdfCreateOptions? _optionsStorage;
    private readonly System.Collections.Generic.Stack<System.Action<IPdfBlock>>? _blockScopes;
    private PdfDocumentSource? _source;
    private PdfPipelineReport? _pipeline;
    private PdfDocumentPages? _pages;
    private PdfDocumentReader? _reader;
    private PdfDocumentRenderer? _render;
    private PdfDocumentResources? _resources;
    private PdfDocumentTextEditor? _text;
    private PdfDocumentImageEditor? _images;
    private PdfDocumentStamper? _stamp;
    private PdfDocumentForms? _forms;
    private PdfDocumentAttachments? _attachments;
    private PdfDocumentBookmarks? _bookmarks;
    private PdfDocumentAnnotations? _annotations;
    private PdfDocumentJavaScript? _javaScript;
    private PdfDocumentSecurity? _security;
    private PdfDocumentRedactions? _redactions;
    private PdfDocumentOptimization? _optimization;
    private PdfDocumentProof? _proof;

    // Metadata
    private string? _title;
    private string? _author;
    private string? _subject;
    private string? _keywords;

    private PdfDocument(PdfCreateOptions? options = null, bool useThemeDefaults = true) {
        _optionsStorage = (options ?? PdfCreateOptions.CreateNeutralOptions()).CreateDocumentSnapshot(useThemeDefaults);
        _optionsStorage.MaterializeAutomaticPdfXProductionMetadata();
        PdfDocumentProperties metadata = _optionsStorage.Properties;
        if (!metadata.HasOnlyDocumentInformationText) {
            throw new ArgumentException("A new PDF takes the title, author, subject and keywords from PdfCreateOptions.Properties. Use ReplaceProperties on the saved PDF to set the other properties.", nameof(options));
        }
        _title = string.IsNullOrEmpty(metadata.Title) ? null : metadata.Title;
        _author = string.IsNullOrEmpty(metadata.Author) ? null : metadata.Author;
        _subject = string.IsNullOrEmpty(metadata.Subject) ? null : metadata.Subject;
        _keywords = string.IsNullOrEmpty(metadata.Keywords) ? null : metadata.Keywords;
        _pipeline = PdfPipelineReport.Created();
        _blockScopes = new System.Collections.Generic.Stack<System.Action<IPdfBlock>>();
        _blockScopes.Push(_blocks.Add);
    }

    private PdfDocument(PdfDocumentSource source, CancellationToken cancellationToken = default) {
        _source = source;
        if (source.DefersArtifact) _ = source.PrimeRead(cancellationToken);
        else _pipeline = PdfPipelineReport.Opened(source, cancellationToken);
    }

    private PdfDocument(PdfDocumentSource source, PdfPipelineReport pipeline) {
        _source = source;
        _pipeline = pipeline;
    }

    private PdfCreateOptions _options => Volatile.Read(ref _optionsStorage) ??
        LazyInitializer.EnsureInitialized(ref _optionsStorage, CreateSourceBackedOptions)!;

    private static PdfCreateOptions CreateSourceBackedOptions() {
        var options = PdfCreateOptions.CreateNeutralOptions();
        options.MaterializeAutomaticPdfXProductionMetadata();
        return options;
    }

    /// <summary>
    /// Creates a new, empty PDF document with optional <paramref name="options"/>.
    /// </summary>
    /// <param name="options">Page size, margins and default font options. When null, sensible defaults are used.</param>
    /// <returns>New <see cref="PdfDocument"/> instance.</returns>
    public static PdfDocument Create(PdfCreateOptions? options = null) => new PdfDocument(options);

    /// <summary>Creates a neutral target for a source format that already owns typography and layout.</summary>
    internal static PdfDocument CreateForImportedLayout(PdfCreateOptions? options = null) =>
        new PdfDocument(options, useThemeDefaults: false);

    /// <summary>
    /// Gets the content builder for ordinary incremental authoring. It uses the same document
    /// flow as <see cref="Compose"/> and cannot add generated content to a loaded PDF.
    /// </summary>
    public PdfContentBuilder Content {
        get {
            EnsureGeneratedDocument();
            return new PdfContentBuilder(this);
        }
    }

    /// <summary>
    /// Creates and composes a PDF document through the canonical authoring DSL.
    /// </summary>
    /// <param name="compose">Document composition callback.</param>
    /// <param name="options">Optional document-wide rendering, catalog, security, and compliance options.</param>
    /// <returns>The composed <see cref="PdfDocument"/>.</returns>
#pragma warning disable RS0026 // The required compose callback keeps this unambiguous next to Create(options).
    public static PdfDocument Create(System.Action<PdfDocumentScope> compose, PdfCreateOptions? options = null) {
#pragma warning restore RS0026
        Guard.NotNull(compose, nameof(compose));
        return new PdfDocument(options).Compose(compose);
    }

#pragma warning disable RS0026, RS0027 // Each input type has one overload.
    /// <summary>Loads a PDF from memory without copying it. Keep the memory unchanged while the document is in use.</summary>
    /// <param name="bytes">The complete PDF file; a byte array converts implicitly.</param>
    /// <param name="options">Optional password, parsing mode, and read limits.</param>
    /// <param name="cancellationToken">Cancels the initial read.</param>
    /// <remarks>The input is already in memory, so <see cref="PdfLoadOptions.InputMode"/> has no effect here.</remarks>
    public static PdfDocument Load(ReadOnlyMemory<byte> bytes, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Pdf, options?.OnReport, () => {
        RejectInputWindow(options);
        return Open(PdfDocumentSource.FromBorrowedMemory(bytes, options), filePath: null, cancellationToken);
    }, LoadDiagnostics);

    /// <summary>
    /// Loads an existing PDF from bytes and snapshots the caller-owned input once.
    /// </summary>
    internal static PdfDocument LoadSnapshot(byte[] pdf, PdfLoadOptions? loadOptions = null,
        Action<OfficeConversionReport>? onReport = null) =>
        OfficeReportDelivery.LoadValue(OfficeLimitOwners.Pdf, onReport, () =>
            new PdfDocument(PdfDocumentSource.FromCallerBytes(pdf, loadOptions)));

    /// <summary>
    /// Opens a byte buffer owned by a trusted OfficeIMO adapter without making another snapshot.
    /// The adapter must never mutate the buffer after this call.
    /// </summary>
    internal static PdfDocument LoadOwned(byte[] pdf, PdfLoadOptions? loadOptions = null,
        CancellationToken cancellationToken = default) =>
        new PdfDocument(PdfDocumentSource.FromOwnedBytes(pdf, loadOptions), cancellationToken);

    /// <summary>Opens an internal immutable window without shrinking the backing buffer.</summary>
    internal static PdfDocument LoadOwned(ReadOnlyMemory<byte> pdf, PdfLoadOptions? loadOptions,
        CancellationToken cancellationToken) =>
        new PdfDocument(PdfDocumentSource.FromOwnedMemory(pdf, loadOptions), cancellationToken);

    /// <summary>Opens canonical writer output whose page count is known, leaving the parse to first use.</summary>
    internal static PdfDocument LoadOwnedRewritten(PdfDocumentSource source, byte[] pdf, int pageCount) =>
        new PdfDocument(source, PdfPipelineReport.Opened(PdfArtifactInfo.CaptureOwnedKnownPageCount(pdf, pageCount)));

    /// <summary>Opens an internally owned artifact together with its already validated canonical parse.</summary>
    internal static PdfDocument LoadOwned(
        byte[] pdf,
        PdfLoadOptions? loadOptions,
        PdfReadDocument readDocument) =>
        new PdfDocument(PdfDocumentSource.FromOwnedBytes(pdf, loadOptions, readDocument));

    /// <summary>Loads a PDF file.</summary>
    /// <param name="path">The PDF file.</param>
    /// <param name="options">Optional password, parsing mode, read limits and input mode.</param>
    /// <param name="cancellationToken">Cancels the initial read.</param>
    /// <remarks>
    /// By default the file is read into a bounded snapshot the document owns. With
    /// <see cref="PdfInputMode.Seekable"/>, the document keeps the file open until it is disposed and reads objects
    /// as they are needed; it protects the file against writes where the system allows that, and falls back to a
    /// bounded snapshot otherwise.
    /// </remarks>
    public static PdfDocument Load(string path, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Pdf, options?.OnReport, () => {
        PdfDocumentSource source = IsSeekable(options, allowWindow: false)
            ? PdfDocumentSource.FromSeekablePath(path, options, cancellationToken)
            : PdfDocumentSource.FromPath(path, options, cancellationToken);
        return Open(source, System.IO.Path.GetFullPath(path), cancellationToken);
    }, LoadDiagnostics);

    /// <summary>Loads a PDF from a readable stream.</summary>
    /// <param name="stream">The stream that holds the PDF.</param>
    /// <param name="options">Optional password, parsing mode, read limits and input mode.</param>
    /// <param name="cancellationToken">Cancels the initial read.</param>
    /// <remarks>
    /// By default a seekable stream is read from the beginning into a buffer the document owns and its position is
    /// restored, so the stream can be disposed or reused after this call. To avoid that copy when the file is already
    /// in a byte array, use <see cref="Load(ReadOnlyMemory{byte}, PdfLoadOptions?, CancellationToken)"/>.
    /// With <see cref="PdfInputMode.Seekable"/>, the PDF starts at the stream's current position and, when
    /// <see cref="PdfLoadOptions.InputLength"/> is set, spans that many bytes, so a PDF embedded in a larger stream can
    /// be read in place. The initial admission scans the whole PDF with bounded reads and encoded streams are fetched
    /// as needed later. Keep the stream open and unchanged until the document is disposed; each operation preserves
    /// its position, and the caller still owns the stream. Use a separate stream for concurrent caller I/O.
    /// A writable, seekable stream read with <see cref="PdfInputMode.Buffered"/> becomes the document's destination:
    /// <see cref="Save(PdfSaveOptions?, CancellationToken)"/> replaces its contents and leaves it open, so keep the stream
    /// open until then. Any other stream is only read; save that document to a path or another stream.
    /// </remarks>
    public static PdfDocument Load(Stream stream, PdfLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Pdf, options?.OnReport, () => {
        PdfDocumentSource source = IsSeekable(options, allowWindow: true)
            ? PdfDocumentSource.FromSeekableStream(stream, options!.InputLength, options, cancellationToken)
            : PdfDocumentSource.FromStream(stream, options, cancellationToken);
        return Open(source, filePath: null, cancellationToken, stream);
    }, LoadDiagnostics);
#pragma warning restore RS0026, RS0027

    /// <summary>Loads a PDF file asynchronously.</summary>
    /// <remarks>
    /// With <see cref="PdfInputMode.Seekable"/> the initial admission reads with bounded synchronous reads, as
    /// <see cref="Load(string, PdfLoadOptions?, CancellationToken)"/> does, and the returned task is already complete.
    /// </remarks>
    public static Task<PdfDocument> LoadAsync(
        string path,
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Pdf, options?.OnReport, async () => {
        PdfDocumentSource source = IsSeekable(options, allowWindow: false)
            ? PdfDocumentSource.FromSeekablePath(path, options, cancellationToken)
            : await PdfDocumentSource.FromPathAsync(path, options, cancellationToken).ConfigureAwait(false);
        return Open(source, System.IO.Path.GetFullPath(path), cancellationToken);
    }, LoadDiagnostics);

    /// <summary>Loads a PDF from a readable stream asynchronously.</summary>
    /// <remarks>
    /// With <see cref="PdfInputMode.Seekable"/> the initial admission reads with bounded synchronous reads, as
    /// <see cref="Load(Stream, PdfLoadOptions?, CancellationToken)"/> does, and the returned task is already complete.
    /// A writable, seekable stream read with <see cref="PdfInputMode.Buffered"/> becomes the destination of a later save.
    /// </remarks>
    public static Task<PdfDocument> LoadAsync(
        Stream stream,
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Pdf, options?.OnReport, async () => {
        PdfDocumentSource source = IsSeekable(options, allowWindow: true)
            ? PdfDocumentSource.FromSeekableStream(stream, options!.InputLength, options, cancellationToken)
            : await PdfDocumentSource.FromStreamAsync(stream, options, cancellationToken).ConfigureAwait(false);
        return Open(source, filePath: null, cancellationToken, stream);
    }, LoadDiagnostics);

    private static PdfDocument Open(PdfDocumentSource source, string? filePath, CancellationToken cancellationToken, Stream? stream = null) {
        PdfDocument document;
        try {
            document = new PdfDocument(source, cancellationToken) {
                _filePath = filePath,
                // A document that still reads from the stream cannot replace its contents.
                _destinationStream = source.IsSeekable ? null : OfficeDocumentLifecycle.ResolveAssociatedDestination(stream, OfficeDocumentAccessMode.ReadWrite)
            };
        } catch {
            // A cancelled first read leaves no document to close the file the source opened.
            source.Dispose();
            throw;
        }
        // The constructor has parsed the file and kept the result, so this costs no second read.
        try {
            source.ThrowIfUnreadable();
        } catch {
            document.Dispose();
            throw;
        }
        return document;
    }

    private static IEnumerable<OfficeDiagnostic> LoadDiagnostics(PdfDocument document) =>
        (document._source?.ReadRepairs() ?? Array.Empty<PdfRepairDiagnostic>()).Select(static repair => new OfficeDiagnostic(
            repair.Code, OfficeDiagnosticSeverity.Warning, repair.Message,
            repair.ObjectNumber is int number ? $"object {number}" : null, OfficeLimitOwners.Pdf));

    private static bool IsSeekable(PdfLoadOptions? loadOptions, bool allowWindow) {
        bool seekable = loadOptions?.InputMode == PdfInputMode.Seekable;
        if (!seekable || !allowWindow) RejectInputWindow(loadOptions);
        return seekable;
    }

    private static void RejectInputWindow(PdfLoadOptions? loadOptions) {
        if (loadOptions?.InputLength is not null) {
            throw new ArgumentException("PdfLoadOptions.InputLength applies only to a stream input with PdfInputMode.Seekable.", nameof(loadOptions));
        }
    }

    /// <summary>
    /// Page editing and extraction operations for this PDF.
    /// </summary>
    public PdfDocumentPages Pages => Volatile.Read(ref _pages) ??
        LazyInitializer.EnsureInitialized(ref _pages, () => new PdfDocumentPages(this))!;

    /// <summary>
    /// Builds the canonical semantic document result using the structured profile by default.
    /// </summary>
    public PdfDocumentReadResult Read(PdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        return PdfDocumentReadEngine.Read(this, PdfLoadOptions.Resolve(options ?? ReadOptions), cancellationToken);
    }

    /// <summary>
    /// Transitional internal access to focused read operations while they move to their canonical capability owners.
    /// This property is not part of the 3.3 public API.
    /// </summary>
    internal PdfDocumentReader Reader => Volatile.Read(ref _reader) ??
        LazyInitializer.EnsureInitialized(ref _reader, () => new PdfDocumentReader(this))!;

    /// <summary>Managed page rendering, drawing projection, and renderer diagnostics.</summary>
    public PdfDocumentRenderer Render => Volatile.Read(ref _render) ??
        LazyInitializer.EnsureInitialized(ref _render, () => new PdfDocumentRenderer(this))!;

    /// <summary>Bounded font and raw object-resource inspection.</summary>
    public PdfDocumentResources Resources => Volatile.Read(ref _resources) ??
        LazyInitializer.EnsureInitialized(ref _resources, () => new PdfDocumentResources(this))!;

    /// <summary>Existing-page text search and editing operations.</summary>
    public PdfDocumentTextEditor TextEditor => Volatile.Read(ref _text) ??
        LazyInitializer.EnsureInitialized(ref _text, () => new PdfDocumentTextEditor(this))!;

    /// <summary>Existing-page image placement discovery and editing operations.</summary>
    public PdfDocumentImageEditor Images => Volatile.Read(ref _images) ??
        LazyInitializer.EnsureInitialized(ref _images, () => new PdfDocumentImageEditor(this))!;

    /// <summary>Existing-document embedded and associated file editing operations.</summary>
    public PdfDocumentAttachments Attachments => Volatile.Read(ref _attachments) ??
        LazyInitializer.EnsureInitialized(ref _attachments, () => new PdfDocumentAttachments(this))!;

    /// <summary>Existing-document bookmark editing operations.</summary>
    public PdfDocumentBookmarks Bookmarks => Volatile.Read(ref _bookmarks) ??
        LazyInitializer.EnsureInitialized(ref _bookmarks, () => new PdfDocumentBookmarks(this))!;

    /// <summary>Existing-document annotation editing operations.</summary>
    public PdfDocumentAnnotations Annotations => Volatile.Read(ref _annotations) ??
        LazyInitializer.EnsureInitialized(ref _annotations, () => new PdfDocumentAnnotations(this))!;

    /// <summary>Explicit active-content operations for named document-level JavaScript.</summary>
    public PdfDocumentJavaScript JavaScript => Volatile.Read(ref _javaScript) ??
        LazyInitializer.EnsureInitialized(ref _javaScript, () => new PdfDocumentJavaScript(this))!;

    /// <summary>Password encryption and digital-signature operations for this PDF.</summary>
    public PdfDocumentSecurity Security => Volatile.Read(ref _security) ??
        LazyInitializer.EnsureInitialized(ref _security, () => new PdfDocumentSecurity(this))!;

    /// <summary>Search, planning, application, and verification operations for permanent redaction.</summary>
    public PdfDocumentRedactions Redactions => Volatile.Read(ref _redactions) ??
        LazyInitializer.EnsureInitialized(ref _redactions, () => new PdfDocumentRedactions(this))!;

    /// <summary>Lossless optimization analysis and rewrite operations for this PDF.</summary>
    public PdfDocumentOptimization Optimization => Volatile.Read(ref _optimization) ??
        LazyInitializer.EnsureInitialized(ref _optimization, () => new PdfDocumentOptimization(this))!;

    /// <summary>Visual and structural preservation proof operations for this PDF.</summary>
    public PdfDocumentProof Proof => Volatile.Read(ref _proof) ??
        LazyInitializer.EnsureInitialized(ref _proof, () => new PdfDocumentProof(this))!;

    /// <summary>
    /// Immutable create/open and mutation history accumulated by this document.
    /// Save and byte-generation results append their own exact output stage.
    /// </summary>
    /// <remarks>
    /// For a document loaded from memory, the first use of this history reads that memory once to record its digest,
    /// so the memory must still be unchanged at that point.
    /// </remarks>
    public PdfPipelineReport Pipeline => GetPipelineReport(CancellationToken.None);

    private PdfPipelineReport GetPipelineReport(CancellationToken cancellationToken) {
        PdfPipelineReport? existing = Volatile.Read(ref _pipeline);
        if (existing is not null) return existing;
        PdfPipelineReport opened = PdfPipelineReport.Opened(_source!, cancellationToken);
        return Interlocked.CompareExchange(ref _pipeline, opened, null) ?? opened;
    }

    private int? OpenedPageCount => Volatile.Read(ref _pipeline)?.Output?.PageCount ?? _source?.ParsedPageCount;

    /// <summary>
    /// Text and image stamping operations for this PDF.
    /// </summary>
    public PdfDocumentStamper Stamp => Volatile.Read(ref _stamp) ??
        LazyInitializer.EnsureInitialized(ref _stamp, () => new PdfDocumentStamper(this))!;

    /// <summary>
    /// Simple AcroForm operations for this PDF.
    /// </summary>
    public PdfDocumentForms Forms => Volatile.Read(ref _forms) ??
        LazyInitializer.EnsureInitialized(ref _forms, () => new PdfDocumentForms(this))!;

    // Internal getters for writer/compose
    internal System.Collections.Generic.IEnumerable<IPdfBlock> Blocks => _blocks;
    internal PdfCreateOptions Options => _options;
    private PdfCreateOptions? _compositionOptions;
    /// <summary>Resolves typed-table defaults from the active composed page, including nested flow.</summary>
    internal PdfCreateOptions CompositionOptions => _compositionOptions ?? _options;

    private System.Action<IPdfBlock> CurrentBlockSink => _blockScopes!.Peek();

    private void AddBlock(IPdfBlock block) {
        EnsureGeneratedDocument();
        Guard.NotNull(block, nameof(block));
        foreach (PdfFootnoteDefinition note in PdfFootnoteTraversal.References(block)) {
            if (!ReferenceEquals(note.Owner, this)) throw new ArgumentException("A footnote reference must belong to the same PDF document.", nameof(block));
            if (block is RowBlock or PdfCanvasBlock)
                throw new NotSupportedException("Page-associated footnotes are not supported in rows of columns or on a canvas.");
        }
        if (block is RowBlock or PdfCanvasBlock)
            foreach (PdfParagraph paragraph in PdfFootnoteTraversal.LiveParagraphs(block)) paragraph.RejectsFootnotes = true;
        block = DirectBlock(block);
        if (block is TableBlock { Style: { BorderFrame: not null, Position: null, ConsumesVerticalFlow: true } } table)
            block = new ContainerBlock(table);
        CurrentBlockSink(block);
    }

    private int _pagedFlowCount;

    /// <summary>Numbers the placed content of this document, so that its anchors and tags stay apart.</summary>
    internal int NextPagedFlowNumber() => System.Threading.Interlocked.Increment(ref _pagedFlowCount);

    internal void AddPagedFlow(PdfPagedFlow flow) => AddBlock(new PagedFlowBlock(flow));

    internal void AddPageBlock(PageBlock pageBlock) { Guard.NotNull(pageBlock, nameof(pageBlock)); AddBlock(pageBlock); }

    internal void AddComposedPage(System.Action<PdfPageBuilder> configure) {
        EnsureGeneratedDocument();
        Guard.NotNull(configure, nameof(configure));
        var snapshot = _options.Clone();
        if (_blocks.Count > 0) {
            snapshot.ClearPageNumberStartOverride();
        }
        var block = new PageBlock(snapshot);
        using (PushBlockScope(block.AddBlock)) {
            PdfCreateOptions? previousOptions = _compositionOptions;
            _compositionOptions = snapshot;
            try {
                var page = new PdfPageBuilder(this, snapshot);
                configure(page);
            } finally {
                _compositionOptions = previousOptions;
            }
        }
        AddPageBlock(block);
    }

    internal System.IDisposable PushBlockScope(System.Action<IPdfBlock> addBlock) {
        EnsureGeneratedDocument();
        Guard.NotNull(addBlock, nameof(addBlock));
        _blockScopes!.Push(addBlock);
        return new Scope(this);
    }

    private void PopScope() {
        if (_blockScopes is { Count: > 1 }) {
            _blockScopes.Pop();
        }
    }

    private void EnsureGeneratedDocument() {
        if (_source is not null) {
            throw new InvalidOperationException("This PDF was opened from existing bytes and cannot accept generated document content. Use Pages, Stamp, Forms, metadata operations, or create a new PdfDocument.");
        }
        Volatile.Write(ref _completedOutput, null);
        DiscardPassedTextPreflight();
    }

    internal byte[] GetBytesForOperation() => GetBytesForOperation(CancellationToken.None);

    internal byte[] GetBytesForOperation(CancellationToken cancellationToken) =>
        _source is null
            ? RenderBytesCore(cancellationToken)
            : PdfDocumentSource.GetWholeArrayOrCopy(_source.GetMemory(cancellationToken));

    internal PdfReadDocument GetReadDocument(
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (_source is not null) {
            return _source.Read(options, cancellationToken);
        }

        return PdfReadDocument.Open(RenderBytesCore(cancellationToken), options, cancellationToken);
    }

    /// <summary>Returns a lazy canonical-parse factory only when this instance owns opened bytes.</summary>
    internal Func<PdfReadDocument>? GetOpenedReadDocumentFactory() =>
        GetOpenedReadDocumentFactory(CancellationToken.None);

    internal Func<PdfReadDocument>? GetOpenedReadDocumentFactory(CancellationToken cancellationToken) {
        PdfDocumentSource? source = _source;
        return source is null ? null : () => source.Read(cancellationToken: cancellationToken);
    }

    /// <summary>Reuses opened bytes under the requested read contract; explicit overrides keep their own parse.</summary>
    internal Func<PdfReadDocument>? GetOpenedReadDocumentFactory(
        PdfLoadOptions? options,
        CancellationToken cancellationToken = default) {
        PdfDocumentSource? source = _source;
        return source is null ? null : () => source.Read(options, cancellationToken);
    }

    /// <summary>
    /// Captures one byte snapshot and its canonical parse for a compound read operation.
    /// Generated documents are rendered once for the complete operation.
    /// </summary>
    internal PdfReadSnapshot GetReadSnapshot(
        PdfLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        GetReadSnapshot(_source, options, cancellationToken);

    private PdfReadSnapshot GetReportSnapshot(
        PdfLoadOptions? options,
        CancellationToken cancellationToken) =>
        GetReadSnapshot(_source?.DetachBorrowed(cancellationToken), options, cancellationToken);

    private PdfReadSnapshot GetReadSnapshot(
        PdfDocumentSource? source,
        PdfLoadOptions? options,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfLoadOptions effectiveOptions = PdfLoadOptions.Resolve(options ?? source?.Options ?? ReadOptions);
        if (source is not null) {
            return new PdfReadSnapshot(source, source.Read(effectiveOptions, cancellationToken), effectiveOptions, cancellationToken);
        }

        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = RenderBytesCore(cancellationToken);
        return new PdfReadSnapshot(bytes, PdfReadDocument.Open(bytes, effectiveOptions, cancellationToken), effectiveOptions);
    }

    /// <summary>The read settings with artifact text included; for opened bytes, an instance whose parse is reused.</summary>
    internal PdfLoadOptions ArtifactTextReadOptions => _source?.ArtifactTextOptions ?? PdfLoadOptions.WithArtifactText(ReadOptions);

    internal PdfLoadOptions ReadOptions {
        get {
            if (_source is not null) {
                return _source.Options;
            }

            PdfStandardEncryptionOptions? encryption = _options.EncryptionSnapshot;
            return encryption is null
                ? PdfLoadOptions.Default
                : new PdfLoadOptions {
                    Password = encryption.UserPassword,
                    AesCryptographyProvider = encryption.AesCryptographyProvider
                };
        }
    }

    internal static PdfDocument FromBytes(byte[] pdf) {
        Guard.NotNull(pdf, nameof(pdf));
        return new PdfDocument(PdfDocumentSource.FromOwnedBytes(pdf, null));
    }

    internal static PdfDocument FromBytes(byte[] pdf, PdfLoadOptions? readOptions) {
        Guard.NotNull(pdf, nameof(pdf));
        return new PdfDocument(PdfDocumentSource.FromOwnedBytes(pdf, readOptions));
    }

    /// <summary>Resolves theme color roles against this document's theme while the returned scope is open.</summary>
    internal PdfThemeColors.Scope UseThemeColors() => PdfThemeColors.Use(Volatile.Read(ref _optionsStorage)?.Theme);

    /// <summary>
    /// Adopts an internal operation result while carrying the source document's read contract forward.
    /// </summary>
    internal PdfDocument ApplyMutation(
        Func<byte[], byte[]> mutation,
        PdfLoadOptions? readOptions = null,
        [System.Runtime.CompilerServices.CallerMemberName] string operationName = "",
        CancellationToken cancellationToken = default) {
        Guard.NotNull(mutation, nameof(mutation));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] inputBytes = GetBytesForOperation(cancellationToken);
        using PdfThemeColors.Scope themeColors = UseThemeColors();
        byte[] outputBytes = mutation(inputBytes);
        cancellationToken.ThrowIfCancellationRequested();
        return WithBytes(inputBytes, outputBytes, readOptions, operationName, cancellationToken: cancellationToken);
    }

    internal PdfDocument WithBytes(
        byte[] inputBytes,
        byte[] pdf,
        PdfLoadOptions? readOptions = null,
        [System.Runtime.CompilerServices.CallerMemberName] string operationName = "",
        PdfReadDocument? validatedReadDocument = null,
        IReadOnlyList<string>? diagnostics = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(inputBytes, nameof(inputBytes));
        cancellationToken.ThrowIfCancellationRequested();
        PdfArtifactInfo input = GetPipelineReport(cancellationToken).Output ?? PdfArtifactInfo.CaptureOwned(inputBytes, ReadOptions, out _, cancellationToken);
        return WithBytes(inputBytes, input, pdf, readOptions, operationName, validatedReadDocument, diagnostics, cancellationToken);
    }

    /// <summary>Adopts an optional readback already validated against the output bytes and read settings.</summary>
    internal PdfDocument WithBytes(
        byte[] inputBytes,
        PdfArtifactInfo input,
        byte[] pdf,
        PdfLoadOptions? readOptions = null,
        [System.Runtime.CompilerServices.CallerMemberName] string operationName = "",
        PdfReadDocument? validatedReadDocument = null,
        IReadOnlyList<string>? diagnostics = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(inputBytes, nameof(inputBytes));
        Guard.NotNull(input, nameof(input));
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        if (validatedReadDocument is not null) {
            PdfArtifactInfo validated = PdfArtifactInfo.CaptureOwnedKnownPageCount(pdf, validatedReadDocument.Pages.Count);
            cancellationToken.ThrowIfCancellationRequested();
            return WithBytes(inputBytes, input, pdf, validated,
                AdoptOutput(readOptions ?? ReadOptions, inputBytes, pdf, validatedReadDocument), operationName, diagnostics);
        }

        PdfLoadOptions effectiveReadOptions = ForGeneratedOutput(readOptions ?? ReadOptions, inputBytes, pdf);
        PdfArtifactInfo output = PdfArtifactInfo.CaptureOwned(pdf, effectiveReadOptions, out PdfReadDocument? readDocument, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocumentSource source = readDocument is null
            ? PdfDocumentSource.FromOwnedBytes(pdf, effectiveReadOptions)
            : PdfDocumentSource.FromOwnedBytes(pdf, effectiveReadOptions, readDocument);
        return WithBytes(inputBytes, input, pdf, output, source, operationName, diagnostics);
    }

    /// <summary>
    /// Adopts bytes produced by the canonical page-rewrite assembler together with its exact page-count evidence.
    /// The immutable output is parsed once, lazily, when a semantic read is first requested.
    /// </summary>
    internal PdfDocument WithCanonicalBytesKnownPageCount(
        byte[] inputBytes,
        PdfArtifactInfo input,
        byte[] pdf,
        int outputPageCount,
        PdfLoadOptions? readOptions = null,
        [System.Runtime.CompilerServices.CallerMemberName] string operationName = "",
        IReadOnlyList<string>? diagnostics = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(inputBytes, nameof(inputBytes));
        Guard.NotNull(input, nameof(input));
        Guard.NotNull(pdf, nameof(pdf));
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentOutOfRangeException.ThrowIfNegative(outputPageCount);

        PdfDocumentSource adopted = AdoptOutput(readOptions ?? ReadOptions, inputBytes, pdf, validatedReadDocument: null);
        PdfArtifactInfo output = PdfArtifactInfo.CaptureOwnedKnownPageCount(pdf, outputPageCount);
        cancellationToken.ThrowIfCancellationRequested();
        return WithBytes(
            inputBytes,
            input,
            pdf,
            output,
            adopted,
            operationName,
            diagnostics);
    }

    /// <summary>
    /// Leaves sizing the read limits of an output until something reads it: many outputs are only saved. Without a
    /// validated reading, the output comes from the canonical rewriter and is parsed on first use.
    /// The source is measured now, so its outputs do not keep it alive.
    /// </summary>
    private PdfDocumentSource AdoptOutput(PdfLoadOptions sourceOptions, byte[] inputBytes, byte[] pdf, PdfReadDocument? validatedReadDocument) {
        PdfDocumentSource? source = _source;
        if (source is null || !source.Memory.Equals((ReadOnlyMemory<byte>)inputBytes)) {
            PdfLoadOptions sized = PdfLoadOptions.ForGeneratedOutput(sourceOptions, inputBytes, pdf);
            return validatedReadDocument is null
                ? PdfDocumentSource.FromOwnedRewrittenBytes(pdf, sized)
                : PdfDocumentSource.FromOwnedBytes(pdf, sized, validatedReadDocument);
        }

        // A caller can change its own options later; the ones captured by the source stay as they are.
        PdfLoadOptions captured = ReferenceEquals(sourceOptions, source.Options) ? sourceOptions : PdfLoadOptions.Resolve(sourceOptions).Clone();
        PdfStructuralMarkerCounts markers = source.GetStructuralMarkers(captured.Limits);
        PdfLoadOptions CreateOptions() => PdfLoadOptions.ForGeneratedOutput(captured, markers, pdf);
        return validatedReadDocument is null
            ? PdfDocumentSource.FromOwnedRewrittenBytes(pdf, CreateOptions)
            : PdfDocumentSource.FromOwnedBytes(pdf, CreateOptions, validatedReadDocument);
    }

    /// <summary>Sizes output read limits, reusing this source's marker scan when the input is its own bytes.</summary>
    private PdfLoadOptions ForGeneratedOutput(PdfLoadOptions sourceOptions, byte[] inputBytes, byte[] pdf) {
        PdfDocumentSource? source = _source;
        if (source is null || !source.Memory.Equals((ReadOnlyMemory<byte>)inputBytes)) {
            return PdfLoadOptions.ForGeneratedOutput(sourceOptions, inputBytes, pdf);
        }

        PdfLoadOptions resolved = PdfLoadOptions.Resolve(sourceOptions);
        return PdfLoadOptions.ForGeneratedOutput(resolved, source.GetStructuralMarkers(resolved.Limits), pdf);
    }

    private PdfDocument WithBytes(
        byte[] inputBytes,
        PdfArtifactInfo input,
        byte[] pdf,
        PdfArtifactInfo output,
        PdfDocumentSource source,
        string operationName,
        IReadOnlyList<string>? diagnostics = null) {
        PdfMutationOperation? mutationOperation = ResolveMutationOperation(operationName);
        PdfMutationExecutionMode executionMode = IsAppendOnly(inputBytes, pdf)
            ? PdfMutationExecutionMode.AppendOnly
            : PdfMutationExecutionMode.FullRewrite;
        var step = new PdfPipelineStep(
            PdfPipelineStepKind.Mutation,
            NormalizeOperationName(operationName),
            succeeded: true,
            input,
            output,
            duration: null,
            mutationOperation,
            executionMode,
            diagnostics);
        return new PdfDocument(source, Pipeline.Append(step));
    }

    /// <summary>
    /// Makes an edit built as a separate internal document the content of this document. The edit is complete
    /// before this runs, so a failed edit never reaches here and leaves the document unchanged. The associated
    /// path, conversion input and editor objects stay; the previous source is released.
    /// </summary>
    internal void Adopt(PdfDocument edited) {
        Guard.NotNull(edited, nameof(edited));
        if (ReferenceEquals(edited, this)) return;
        PdfDocumentSource? previous = _source;
        PdfDocumentSource? next = edited._source;
        if (next is null) {
            throw new InvalidOperationException("An edit must produce PDF bytes.");
        }

        PdfPipelineReport? pipeline = Volatile.Read(ref edited._pipeline);
        edited._source = null;
        edited._pipeline = null;
        _source = next;
        Volatile.Write(ref _pipeline, pipeline);
        Volatile.Write(ref _completedOutput, null);
        DiscardPassedTextPreflight();
        if (previous is not null && !ReferenceEquals(previous, next)) previous.Dispose();
    }

    /// <summary>Makes edited bytes the content of this document and records the edit in the pipeline.</summary>
    internal void AdoptBytes(byte[] inputBytes, byte[] outputBytes, PdfLoadOptions? readOptions, string operationName, CancellationToken cancellationToken = default) =>
        Adopt(WithBytes(inputBytes, outputBytes, readOptions, operationName, cancellationToken: cancellationToken));

    /// <summary>Makes an editor's output the content of this document and returns the editor's evidence.</summary>
    internal T ApplyEdit<T>(T result, string operationName, CancellationToken cancellationToken = default) where T : class, IPdfEditOutput {
        Guard.NotNull(result, nameof(result));
        AdoptBytes(result.PdfBytes, result.EditReadOptions, operationName, cancellationToken);
        return result;
    }

    /// <summary>Makes edited bytes the content of this document, using the current bytes as the edit input.</summary>
    internal void AdoptBytes(byte[] outputBytes, PdfLoadOptions? readOptions, string operationName, CancellationToken cancellationToken = default) =>
        AdoptBytes(GetBytesForOperation(cancellationToken), outputBytes, readOptions, operationName, cancellationToken);

    private sealed class Scope : System.IDisposable {
        private readonly PdfDocument _doc;
        private bool _disposed;
        public Scope(PdfDocument doc) { _doc = doc; }
        public void Dispose() {
            if (_disposed) return;
            _doc.PopScope();
            _disposed = true;
        }
    }
}
