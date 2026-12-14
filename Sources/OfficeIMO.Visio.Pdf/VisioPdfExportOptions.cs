using OfficeIMO.Pdf;

namespace OfficeIMO.Visio.Pdf;

/// <summary>Selects the PDF content contract.</summary>
public enum VisioPdfProjectionMode {
    /// <summary>Searchable semantic text and topology with optional preview assets instead of the drawing.</summary>
    SemanticReport = 0,
    /// <summary>One physical PDF page per source page, drawn as vector artwork from cached diagram Drawing scenes. This is the default.</summary>
    DiagramPages = 1
}

/// <summary>Controls the loss-aware Visio-to-PDF projection.</summary>
/// <remarks>
/// <see cref="Mode"/> chooses the content contract. <see cref="SourceName"/>, <see cref="PdfOptions"/> and the shared output
/// settings apply to both modes. <see cref="DrawingOptions"/> configures <see cref="VisioPdfProjectionMode.DiagramPages"/>;
/// <see cref="VisioOptions"/> and <see cref="ProjectionOptions"/> configure <see cref="VisioPdfProjectionMode.SemanticReport"/>.
/// <see cref="OfficeOutputOptions.LossPolicy"/> is the only loss switch: the loss settings inside <see cref="DrawingOptions"/>
/// and <see cref="ProjectionOptions"/> are not read. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits the written PDF.
/// The conversion formats no culture-dependent values and reports no progress, so <see cref="OfficeOutputOptions.Culture"/>
/// and <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class VisioPdfExportOptions : OfficeOutputOptions {
    private VisioDocumentProjectionOptions _visioOptions = new VisioDocumentProjectionOptions();
    private PdfProjectionOptions _projectionOptions = new PdfProjectionOptions();
    private VisioDrawingOptions _drawingOptions = new VisioDrawingOptions();
    private PdfCreateOptions _pdfOptions = new PdfCreateOptions();

    /// <summary>PDF content contract. Defaults to <see cref="VisioPdfProjectionMode.DiagramPages"/>; select <see cref="VisioPdfProjectionMode.SemanticReport"/> explicitly for the text and topology report.</summary>
    public VisioPdfProjectionMode Mode { get; set; } = VisioPdfProjectionMode.DiagramPages;

    /// <summary>Optional logical source name recorded in conversion diagnostics. Loaded documents use their associated path by default.</summary>
    public string? SourceName { get; set; }

    /// <summary>Visio-owned source projection settings, used only by <see cref="VisioPdfProjectionMode.SemanticReport"/>.</summary>
    public VisioDocumentProjectionOptions VisioOptions {
        get => _visioOptions;
        set => _visioOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Page, asset, link and form handling of the semantic report, used only by <see cref="VisioPdfProjectionMode.SemanticReport"/>.
    /// PDF writer settings come from <see cref="PdfOptions"/>, so <see cref="PdfProjectionOptions.PdfOptions"/> must stay null.
    /// </summary>
    public PdfProjectionOptions ProjectionOptions {
        get => _projectionOptions;
        set => _projectionOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Visio-owned diagram projection settings, used only by <see cref="VisioPdfProjectionMode.DiagramPages"/>. A non-null <see cref="SourceName"/> replaces the source name set here.</summary>
    public VisioDrawingOptions DrawingOptions {
        get => _drawingOptions;
        set => _drawingOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>PDF writer settings for both modes. Source page sizes and zero margins take precedence for diagram pages; page styling is neutral unless <see cref="PdfCreateOptions.Theme"/> is set.</summary>
    public PdfCreateOptions PdfOptions {
        get => _pdfOptions;
        set => _pdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings, including every nested settings object.</summary>
    public VisioPdfExportOptions Clone() => (VisioPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new VisioPdfExportOptions {
            Mode = Mode,
            SourceName = SourceName,
            VisioOptions = VisioOptions.Clone(),
            ProjectionOptions = ProjectionOptions.Clone(),
            DrawingOptions = DrawingOptions.Clone(),
            PdfOptions = PdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Visio to PDF");
        if (Progress != null) throw new ArgumentException("Visio to PDF conversion reports no progress, so Progress must stay null.", nameof(Progress));
        if (FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("FileConflict = Rename is not supported; PDF saves write only to the path they are given.", nameof(FileConflict));
        if (!Enum.IsDefined(typeof(VisioPdfProjectionMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
        if (SourceName != null && string.IsNullOrWhiteSpace(SourceName)) {
            throw new ArgumentException("Source name is required for conversion diagnostics.", nameof(SourceName));
        }
        if (PdfOptions.MaxGeneratedOutputBytes != null)
            throw new ArgumentException("Set MaxOutputBytes on VisioPdfExportOptions instead of PdfOptions.MaxGeneratedOutputBytes.", nameof(PdfOptions));
        if (ProjectionOptions.PdfOptions != null)
            throw new ArgumentException("Set PDF writer settings on VisioPdfExportOptions.PdfOptions instead of ProjectionOptions.PdfOptions.", nameof(ProjectionOptions));
        if (DrawingOptions.LossPolicy == OfficeLossPolicy.Fail || ProjectionOptions.LossPolicy == OfficeLossPolicy.Fail)
            throw new ArgumentException("Set LossPolicy on VisioPdfExportOptions, not on the nested drawing or projection options.", nameof(LossPolicy));
    }

    internal static VisioPdfExportOptions CreateEffective(VisioPdfExportOptions? options) {
        VisioPdfExportOptions effective = (options ?? new VisioPdfExportOptions()).Clone();
        effective.Validate();
        return effective;
    }

    internal PdfCreateOptions CreatePdfSnapshot() {
        PdfCreateOptions snapshot = PdfCreateOptions.CreateConversionSnapshot(PdfOptions);
        snapshot.MaxGeneratedOutputBytes = MaxOutputBytes;
        return snapshot;
    }
}
