namespace OfficeIMO.Reader;

/// <summary>
/// The detected input kind used by <see cref="OfficeDocumentReader"/>.
/// </summary>
public enum ReaderInputKind {
    /// <summary>
    /// Unknown/other file kind treated as plain text.
    /// </summary>
    Unknown = 0,
    /// <summary>
    /// Word document (DOCX/DOCM/DOC).
    /// </summary>
    Word = 1,
    /// <summary>
    /// Excel workbook (XLSX/XLSM/XLS).
    /// </summary>
    Excel = 2,
    /// <summary>
    /// PowerPoint presentation (PPTX/PPTM/PPT/POT/PPS).
    /// </summary>
    PowerPoint = 3,
    /// <summary>
    /// Markdown text file.
    /// </summary>
    Markdown = 4,
    /// <summary>
    /// Generic text file.
    /// </summary>
    Text = 5,
    /// <summary>
    /// PDF document.
    /// </summary>
    Pdf = 6,
    /// <summary>
    /// CSV/TSV structured text.
    /// </summary>
    Csv = 7,
    /// <summary>
    /// JSON structured text.
    /// </summary>
    Json = 8,
    /// <summary>
    /// XML structured text.
    /// </summary>
    Xml = 9,
    /// <summary>
    /// HTML document.
    /// </summary>
    Html = 10,
    /// <summary>
    /// ZIP archive.
    /// </summary>
    Zip = 11,
    /// <summary>
    /// EPUB e-book archive.
    /// </summary>
    Epub = 12,
    /// <summary>
    /// Visio drawing (VSDX/VSDM/VSTX/VSTM).
    /// </summary>
    Visio = 13,
    /// <summary>
    /// YAML structured text.
    /// </summary>
    Yaml = 14,
    /// <summary>
    /// Rich Text Format document.
    /// </summary>
    Rtf = 15,
    /// <summary>
    /// OpenDocument Text, Spreadsheet, or Presentation package.
    /// </summary>
    OpenDocument = 16,
    /// <summary>
    /// AsciiDoc technical document.
    /// </summary>
    AsciiDoc = 17,
    /// <summary>
    /// Bounded-profile LaTeX technical document.
    /// </summary>
    Latex = 18,
    /// <summary>
    /// Email, Outlook item, TNEF payload, or mbox mailbox.
    /// </summary>
    Email = 19,
    /// <summary>
    /// Offline Microsoft OneNote artifact.
    /// </summary>
    OneNote = 20,
    /// <summary>
    /// Standalone iCalendar stream.
    /// </summary>
    Calendar = 21,
    /// <summary>
    /// Standalone vCard stream.
    /// </summary>
    VCard = 22,
    /// <summary>
    /// Outline Processor Markup Language document.
    /// </summary>
    Opml = 23,
    /// <summary>
    /// DocBook XML article or book.
    /// </summary>
    DocBook = 24,
    /// <summary>
    /// Apple Pages, Numbers, or Keynote document.
    /// </summary>
    IWork = 25,
    /// <summary>Native XPS or OpenXPS fixed-page package.</summary>
    Xps = 26,
    /// <summary>Compiled HTML Help archive.</summary>
    Chm = 27,
    /// <summary>DjVu scanned document with optional stored text.</summary>
    DjVu = 28,
    /// <summary>DBF/xBase table.</summary>
    Dbf = 29,
    /// <summary>Microsoft Publisher publication.</summary>
    Publisher = 30,
    /// <summary>TOML configuration file, such as pyproject.toml or Cargo.toml.</summary>
    Toml = 31,
    /// <summary>FictionBook 2 ebook input.</summary>
    Fb2 = 32,
    /// <summary>Mobipocket and Kindle ebook input.</summary>
    Mobi = 33,
    /// <summary>Comic book archive input.</summary>
    Comic = 34,
    /// <summary>Microsoft Access MDB or ACCDB database.</summary>
    Access = 35,
    /// <summary>Microsoft Project schedules and document templates.</summary>
    Project = 36
}

/// <summary>
/// A normalized extraction chunk produced by <see cref="OfficeDocumentReader"/>.
/// </summary>
public sealed class ReaderChunk {
    internal ReaderChunk CopyForContainer() => (ReaderChunk)MemberwiseClone();

    internal ReaderChunk CopyForContainer(string sourcePath, string? handlerSourcePath = null) {
        string? originalRoot = handlerSourcePath ?? Location.Path;
        string RebasePath(string? path) => ReaderNestedContent.IsDescendantPath(path, originalRoot)
            ? sourcePath + path!.Substring(originalRoot!.Length)
            : sourcePath;

        ReaderChunk copy = CopyForContainer();
        copy.Location = ReaderHierarchicalChunker.CloneLocation(Location);
        copy.Location.Path = RebasePath(Location.Path);
        if (Tables is { Count: > 0 }) {
            copy.Tables = Tables.Select(table => {
                ReaderLocation location = ReaderHierarchicalChunker.CloneLocation(table.Location);
                location.Path = RebasePath(location.Path);
                return table.CopyWithLocation(location);
            }).ToArray();
        }
        return copy;
    }

    // Adapter projections can span multiple bounded chunks while remaining one
    // logical Markdown block. This is an internal aggregation contract, written to
    // JSON only when set so a restored result joins the same parts.
    [System.Text.Json.Serialization.JsonInclude]
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingDefault)]
    internal bool ContinuesPreviousChunk { get; set; }

    /// <summary>The blocks this chunk joins, for a reader that knows them. They are not stored with the chunk.</summary>
    internal ReaderChunkParts? Parts { get; set; }

    /// <summary>
    /// Stable, ASCII-only identifier.
    /// </summary>
    public string Id { get; set; } = string.Empty;

    /// <summary>
    /// The kind of input that produced this chunk.
    /// </summary>
    public ReaderInputKind Kind { get; set; }

    /// <summary>
    /// Source location information for citations and debugging.
    /// </summary>
    public ReaderLocation Location {
        // Created on first read: producers almost always assign their own location.
        get => _location ??= new ReaderLocation();
        set => _location = value;
    }
    private ReaderLocation? _location;

    /// <summary>
    /// Stable identifier for the source document.
    /// For file-based reads this is deterministic for a given normalized path.
    /// </summary>
    public string? SourceId { get; set; }

    /// <summary>
    /// Optional content hash for the source document (for incremental upserts).
    /// </summary>
    public string? SourceHash { get; set; }

    /// <summary>
    /// Optional content hash for this chunk (for incremental upserts).
    /// </summary>
    public string? ChunkHash { get; set; }

    /// <summary>
    /// Optional source last-write timestamp (UTC) when available.
    /// </summary>
    public DateTime? SourceLastWriteUtc { get; set; }

    /// <summary>
    /// Optional source length in bytes when available.
    /// </summary>
    [System.Text.Json.Serialization.JsonPropertyName("sourceLengthBytes")]
    public long? SourceLength { get; set; }

    /// <summary>
    /// Estimated token count (best-effort heuristic) for prompt budgeting.
    /// </summary>
    public int? TokenEstimate { get; set; }

    /// <summary>
    /// Plain text representation of the chunk.
    /// </summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// Optional Markdown representation of the chunk.
    /// </summary>
    public string? Markdown { get; set; }

    /// <summary>
    /// Optional structured tables extracted from this chunk.
    /// </summary>
    public IReadOnlyList<ReaderTable>? Tables { get; set; }

    /// <summary>
    /// Optional structured visual fence metadata extracted from this chunk.
    /// </summary>
    public IReadOnlyList<ReaderVisual>? Visuals { get; set; }

    /// <summary>
    /// Optional structured form fields extracted from this chunk.
    /// </summary>
    public IReadOnlyList<ReaderFormField>? FormFields { get; set; }

    /// <summary>
    /// Optional passive action summaries extracted from this chunk.
    /// </summary>
    public IReadOnlyList<ReaderActionSummary>? Actions { get; set; }

    /// <summary>
    /// Optional source-specific diagnostics and structural counters for this chunk.
    /// </summary>
    public ReaderChunkDiagnostics? Diagnostics { get; set; }

    /// <summary>
    /// Optional warnings about truncation or unsupported content.
    /// </summary>
    public IReadOnlyList<string>? Warnings { get; set; }
}

/// <summary>
/// Optional source diagnostics and structural counters attached to a reader chunk.
/// </summary>
public sealed class ReaderChunkDiagnostics {
    /// <summary>Source adapter that produced the diagnostics, for example "pdf".</summary>
    public string SourceKind { get; init; } = string.Empty;

    /// <summary>Total logical page count in the loaded source document.</summary>
    public int PageCount { get; init; }

    /// <summary>Number of pages selected for this read operation.</summary>
    public int SelectedPageCount { get; init; }

    /// <summary>One-based PDF page number for page-scoped chunks, when applicable.</summary>
    public int? PageNumber { get; init; }

    /// <summary>Number of logical tables in the selected scope.</summary>
    public int TableCount { get; init; }

    /// <summary>Number of logical tables in the selected scope that expose placement geometry.</summary>
    public int TableGeometryCount { get; init; }

    /// <summary>Ratio of tables with placement geometry to all tables in the selected scope.</summary>
    public double TableGeometryCoverage { get; init; }

    /// <summary>Lowest table detection confidence in the selected scope, when tables are present.</summary>
    public double? MinTableConfidence { get; init; }

    /// <summary>Average table detection confidence in the selected scope, when tables are present.</summary>
    public double? AverageTableConfidence { get; init; }

    /// <summary>Number of logical tables whose confidence is below the reader's high-confidence threshold.</summary>
    public int LowConfidenceTableCount { get; init; }

    /// <summary>Number of numeric-looking table columns in the selected scope.</summary>
    public int NumericTableColumnCount { get; init; }

    /// <summary>Number of table columns whose names could not be established from source structure.</summary>
    public int UnnamedTableColumnCount { get; init; }

    /// <summary>Number of expected table cells that were empty or unavailable in the selected scope.</summary>
    public int MissingTableCellCount { get; init; }

    /// <summary>Number of logical images in the selected scope.</summary>
    public int ImageCount { get; init; }

    /// <summary>Number of logical images in the selected scope that expose placement geometry.</summary>
    public int ImageGeometryCount { get; init; }

    /// <summary>Ratio of images with placement geometry to all images in the selected scope.</summary>
    public double ImageGeometryCoverage { get; init; }

    /// <summary>Number of logical images in the selected scope whose primary placement is not axis-aligned.</summary>
    public int ImageNonAxisAlignedCount { get; init; }

    /// <summary>Ratio of non-axis-aligned image placements to all images with placement geometry in the selected scope.</summary>
    public double ImageNonAxisAlignedCoverage { get; init; }

    /// <summary>Number of logical link annotations in the selected scope.</summary>
    public int LinkCount { get; init; }

    /// <summary>True when the source exposes readable XMP metadata.</summary>
    public bool HasXmpMetadata { get; init; }

    /// <summary>Number of readable output intents in the source document catalog.</summary>
    public int OutputIntentCount { get; init; }

    /// <summary>Number of readable embedded or associated file attachments in the source document.</summary>
    public int AttachmentCount { get; init; }

    /// <summary>True when the source exposes tagged PDF structure metadata.</summary>
    public bool HasTaggedContent { get; init; }

    /// <summary>Number of readable tagged PDF structure elements in the source document.</summary>
    public int TaggedStructureElementCount { get; init; }

    /// <summary>Number of readable tagged PDF marked-content references in the source document.</summary>
    public int TaggedMarkedContentReferenceCount { get; init; }

    /// <summary>Number of readable optional-content groups/layers in the source document catalog.</summary>
    public int OptionalContentGroupCount { get; init; }

    /// <summary>Number of optional-content groups/layers initially hidden by the default configuration.</summary>
    public int OptionalContentInitiallyHiddenCount { get; init; }

    /// <summary>Number of optional-content groups/layers locked by the default configuration.</summary>
    public int OptionalContentLockedCount { get; init; }

    /// <summary>True when the source exposes a readable document open action.</summary>
    public bool HasOpenAction { get; init; }

    /// <summary>True when the source exposes active catalog-level actions.</summary>
    public bool HasCatalogActions { get; init; }

    /// <summary>True when the selected chunk scope exposes page-level actions.</summary>
    public bool HasPageActions { get; init; }

    /// <summary>True when the selected chunk scope exposes annotation-level actions.</summary>
    public bool HasAnnotationActions { get; init; }

    /// <summary>True when the source exposes active catalog, selected page, or selected annotation actions.</summary>
    public bool HasActiveContent { get; init; }

    /// <summary>Number of selected actions whose type can execute script, launch external content, submit/import data, or play rich media.</summary>
    public int PotentiallyUnsafeActionCount { get; init; }

    /// <summary>Number of selected JavaScript actions.</summary>
    public int JavaScriptActionCount { get; init; }

    /// <summary>Number of selected launch actions.</summary>
    public int LaunchActionCount { get; init; }

    /// <summary>Number of selected form submission actions.</summary>
    public int SubmitFormActionCount { get; init; }

    /// <summary>Number of selected import-data actions.</summary>
    public int ImportDataActionCount { get; init; }

    /// <summary>Number of active catalog-level actions in the loaded source document.</summary>
    public int CatalogActionCount { get; init; }

    /// <summary>Number of page-level actions in the loaded source document.</summary>
    public int PageActionCount { get; init; }

    /// <summary>Number of page-level actions in this chunk's selected page scope.</summary>
    public int SelectedPageActionCount { get; init; }

    /// <summary>Number of annotation-level actions in the loaded source document.</summary>
    public int AnnotationActionCount { get; init; }

    /// <summary>Number of annotation-level actions in this chunk's selected page scope.</summary>
    public int SelectedAnnotationActionCount { get; init; }

    /// <summary>Total form field count in the loaded source document.</summary>
    public int FormFieldCount { get; init; }

    /// <summary>Total form widget count in the loaded source document.</summary>
    public int FormWidgetCount { get; init; }

    /// <summary>Number of form widgets in this chunk's selected page scope.</summary>
    public int SelectedFormWidgetCount { get; init; }

    /// <summary>Number of selected form widgets that expose a current appearance state.</summary>
    public int SelectedFormWidgetAppearanceStateCount { get; init; }

    /// <summary>Ratio of selected form widgets with a current appearance state to all selected form widgets.</summary>
    public double SelectedFormWidgetAppearanceStateCoverage { get; init; }

    /// <summary>Total readable normal appearance states across selected form widgets.</summary>
    public int SelectedFormWidgetNormalAppearanceStateCount { get; init; }

    /// <summary>True when the source exposes encryption, signature, permission, or incremental-update markers.</summary>
    public bool HasSecurityState { get; init; }

    /// <summary>True when the source PDF contains an encryption marker.</summary>
    public bool HasEncryption { get; init; }

    /// <summary>True when the source PDF contains signature markers, fields, or values.</summary>
    public bool HasSignatures { get; init; }

    /// <summary>True when the source PDF contains incremental-update markers.</summary>
    public bool HasIncrementalUpdates { get; init; }

    /// <summary>Number of readable PDF revision markers.</summary>
    public int RevisionCount { get; init; }

    /// <summary>True when mutation should preserve the existing PDF by appending a new revision.</summary>
    public bool RequiresAppendOnlyMutation { get; init; }
}

/// <summary>
/// Generic location metadata used across supported formats.
/// </summary>
public sealed class ReaderLocation {
    // Line ranges and heading sections come from Markdown and similar sources, so the locations of other formats, of
    // which a document can have thousands, do not carry their fields.
    private SectionDetails? _section;
    private SectionDetails EnsureSection() => _section ??= new SectionDetails();

    /// <summary>Explicit native reading-order position across physical containers. Null retains canonical container order.</summary>
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public long? LogicalOrder { get; set; }
    /// <summary>
    /// Source path used for citations.
    /// </summary>
    public string? Path { get; set; }

    /// <summary>
    /// Optional emitted chunk index (0-based) in the order produced by <see cref="OfficeDocumentReader"/>.
    /// </summary>
    public int? BlockIndex { get; set; }

    /// <summary>
    /// Optional source block index within the input document (producer-defined).
    /// For Word, this is the first block index included in the emitted chunk.
    /// </summary>
    public int? SourceBlockIndex { get; set; }

    /// <summary>
    /// Optional 1-based source start line number when the reader can map it accurately.
    /// </summary>
    public int? StartLine {
        get => _section?.StartLine;
        set { if (value != null || _section != null) EnsureSection().StartLine = value; }
    }

    /// <summary>
    /// Optional 1-based source end line number when the reader can map it accurately.
    /// </summary>
    public int? EndLine {
        get => _section?.EndLine;
        set { if (value != null || _section != null) EnsureSection().EndLine = value; }
    }

    /// <summary>
    /// Optional 1-based normalized markdown start line used for parser-aware markdown provenance.
    /// </summary>
    public int? NormalizedStartLine {
        get => _section?.NormalizedStartLine;
        set { if (value != null || _section != null) EnsureSection().NormalizedStartLine = value; }
    }

    /// <summary>
    /// Optional 1-based normalized markdown end line used for parser-aware markdown provenance.
    /// </summary>
    public int? NormalizedEndLine {
        get => _section?.NormalizedEndLine;
        set { if (value != null || _section != null) EnsureSection().NormalizedEndLine = value; }
    }

    /// <summary>
    /// Optional heading path label (for example "H1 &gt; H2").
    /// </summary>
    public string? HeadingPath { get; set; }

    /// <summary>
    /// Escaped heading path used by hierarchy projections. Normal Reader output keeps
    /// <see cref="HeadingPath"/> as the original display value. This value is transported so a
    /// serialized read result can reproduce the same hierarchy as the in-memory result.
    /// </summary>
    public string? HierarchyHeadingPath {
        get => _section?.HierarchyHeadingPath;
        set { if (value != null || _section != null) EnsureSection().HierarchyHeadingPath = value; }
    }

    /// <summary>Display-path snapshot associated with <see cref="HierarchyHeadingPath"/>.</summary>
    internal string? HierarchyHeadingDisplayPath {
        get => _section?.HierarchyHeadingDisplayPath;
        set { if (value != null || _section != null) EnsureSection().HierarchyHeadingDisplayPath = value; }
    }

    /// <summary>
    /// Optional unique slug/anchor for the active heading section.
    /// </summary>
    public string? HeadingSlug {
        get => _section?.HeadingSlug;
        set { if (value != null || _section != null) EnsureSection().HeadingSlug = value; }
    }

    /// <summary>
    /// Optional source block kind label (for example "heading", "paragraph", "code").
    /// </summary>
    public string? SourceBlockKind { get; set; }

    /// <summary>
    /// Optional deterministic anchor for the first logical block included in the chunk.
    /// For markdown this can identify a heading section or a sub-block within that section.
    /// </summary>
    public string? BlockAnchor { get; set; }

    /// <summary>
    /// Optional sheet name (Excel).
    /// </summary>
    public string? Sheet { get; set; }

    /// <summary>
    /// Optional source cell or range descriptor in A1 notation. For containers with multiple
    /// tables, <see cref="TableIndex"/> identifies the table whose coordinates are used.
    /// </summary>
    public string? A1Range { get; set; }

    /// <summary>
    /// Optional 1-based slide number (PowerPoint).
    /// </summary>
    public int? Slide { get; set; }

    /// <summary>
    /// Optional 1-based page number (PDF).
    /// </summary>
    [System.Text.Json.Serialization.JsonPropertyName("page")]
    public int? PageNumber { get; set; }

    /// <summary>
    /// Optional 0-based table index within the closest source container, such as a PDF page or spreadsheet sheet.
    /// </summary>
    public int? TableIndex { get; set; }

    /// <summary>Where the picture of this location stands in the text around it.</summary>
    internal ReaderPicturePlace? PicturePlace {
        get => _section?.PicturePlace;
        set { if (value != null || _section != null) EnsureSection().PicturePlace = value; }
    }

    /// <summary>The place of the picture among those of its document, for the location of text recognized in it.</summary>
    internal int? PictureOrder {
        get => _section?.PictureOrder;
        set { if (value != null || _section != null) EnsureSection().PictureOrder = value; }
    }

    private sealed class SectionDetails {
        internal ReaderPicturePlace? PicturePlace;
        internal int? PictureOrder;
        internal int? StartLine;
        internal int? EndLine;
        internal int? NormalizedStartLine;
        internal int? NormalizedEndLine;
        internal string? HierarchyHeadingPath;
        internal string? HierarchyHeadingDisplayPath;
        internal string? HeadingSlug;
    }
}
