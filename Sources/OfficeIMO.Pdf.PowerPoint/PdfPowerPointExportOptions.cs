using OfficeIMO.Drawing;
using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

/// <summary>Defines how PDF content is reconstructed in PowerPoint.</summary>
public enum PowerPointPdfImportMode {
    /// <summary>Creates one high-fidelity rendered image slide per PDF page.</summary>
    VisualPages = 0,
    /// <summary>Reconstructs detected tables as editable PowerPoint tables.</summary>
    EditableTables = 1,
    /// <summary>Keeps a rendered visual page and overlays detected tables as editable PowerPoint tables.</summary>
    HybridVisualAndEditableTables = 2,
    /// <summary>Reconstructs text, detected tables, safe vector primitives, and supported images as editable slide objects.</summary>
    EditableContent = 3,
    /// <summary>
    /// Selects the richest safe projection available from the supplied source model. An opened PDF resolves to
    /// <see cref="EditableContent"/>; an already reduced logical PDF model resolves to <see cref="EditableTables"/>.
    /// </summary>
    Auto = 4
}

/// <summary>
/// Options for importing PDF content into a PowerPoint presentation.
/// </summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits both the rendered page images and the saved presentation. The
/// conversion reports no progress and formats no culture-dependent values, so <see cref="OfficeOutputOptions.Progress"/> and
/// <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfPowerPointExportOptions : OfficeOutputOptions {
    /// <summary>Default for <see cref="MaxPages"/>: 100 pages.</summary>
    public static int DefaultMaxPages => 100;

    /// <summary>Default for <see cref="MaxEditableObjectsPerPage"/>: 5,000 objects.</summary>
    public static int DefaultMaxEditableObjectsPerPage => 5_000;

    /// <summary>Default <see cref="OfficeImageExportOptions.Scale"/> of <see cref="PageImages"/>: 1.5, which renders at 144 DPI.</summary>
    public const double DefaultPageImageScale = 1.5D;

    private OfficeIMO.Pdf.PdfLoadOptions _readOptions = new();
    private OfficeIMO.Pdf.PdfImageExportOptions _pageImages = CreateDefaultPageImages();
    private OfficeIMO.Pdf.PdfLogicalTableContinuationOptions _tableContinuation = new OfficeIMO.Pdf.PdfLogicalTableContinuationOptions() {
        // Imports keep repeated body rows and merge every compatible continuation unless asked otherwise.
        SuppressRepeatedBodyHeaderRows = false,
        MinConfidence = 0D
    };

    /// <summary>Cancellation observed during page rendering and at page, slide, and table boundaries. Set on the call's copy.</summary>
    internal CancellationToken CancellationToken { get; set; }

    /// <summary>Whether the slides become ODP, where PowerPoint draws its underline below every link, whatever the file says.</summary>
    internal bool ForOpenDocument { get; set; }

    /// <summary>Import strategy. Defaults to the richest safe projection available from the supplied source model.</summary>
    public PowerPointPdfImportMode Mode { get; set; } = PowerPointPdfImportMode.Auto;

    /// <summary>
    /// Semantic read settings (page selection, pipeline and profile) used when importing an opened document. The page selection
    /// also controls visual and hybrid imports. Pages are parsed with the settings the document was opened with.
    /// When importing an already reconstructed logical result, only its page selection is applied.
    /// </summary>
    public OfficeIMO.Pdf.PdfLoadOptions ReadOptions {
        get => _readOptions;
        set => _readOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Raster settings for the rendered pages of visual and hybrid imports, including the fonts and text shaper used when the
    /// PDF does not embed a supported font program. Defaults to <see cref="DefaultPageImageScale"/> with
    /// <see cref="OfficeIMO.Pdf.PdfImageExportOptions.ContinueOnError"/> on, so a page that cannot be rendered becomes a
    /// placeholder slide; turn it off to stop the import instead.
    /// </summary>
    /// <remarks>
    /// The shared settings of these options (<see cref="OfficeOutputOptions.LossPolicy"/>, <see cref="OfficeOutputOptions.MaxOutputBytes"/>
    /// and the rest) come from this object for the whole call. Pages are selected with <see cref="OfficeIMO.Pdf.PdfLoadOptions.PageSelector"/>
    /// on <see cref="ReadOptions"/> and limited by <see cref="MaxPages"/>, so <see cref="OfficeImageExportOptions.PageSelector"/> must stay
    /// null and <see cref="OfficeImageExportOptions.MaxOutputs"/> at its default. The format must be PNG or JPEG.
    /// </remarks>
    public OfficeIMO.Pdf.PdfImageExportOptions PageImages {
        get => _pageImages;
        set => _pageImages = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Maximum source pages processed by one import, in every mode. Defaults to <see cref="DefaultMaxPages"/>.</summary>
    public int MaxPages { get; set; } = DefaultMaxPages;

    /// <summary>Creates the visual-page profile that places one rendered PDF page image on each slide.</summary>
    public static PdfPowerPointExportOptions CreateVisualPages() => new PdfPowerPointExportOptions {
        Mode = PowerPointPdfImportMode.VisualPages
    };

    /// <summary>Creates the editable-table reconstruction profile.</summary>
    public static PdfPowerPointExportOptions CreateEditableTables() => new PdfPowerPointExportOptions {
        Mode = PowerPointPdfImportMode.EditableTables
    };

    /// <summary>Creates the hybrid visual-page plus editable-table overlay profile.</summary>
    public static PdfPowerPointExportOptions CreateHybrid() => new PdfPowerPointExportOptions {
        Mode = PowerPointPdfImportMode.HybridVisualAndEditableTables
    };

    /// <summary>Creates the semantic editable-content reconstruction profile.</summary>
    public static PdfPowerPointExportOptions CreateEditableContent() => new PdfPowerPointExportOptions {
        Mode = PowerPointPdfImportMode.EditableContent
    };

    /// <summary>
    /// Maximum editable text boxes, vector shapes, images, and tables created for one source page. Defaults to
    /// <see cref="DefaultMaxEditableObjectsPerPage"/>.
    /// </summary>
    public int MaxEditableObjectsPerPage { get; set; } = DefaultMaxEditableObjectsPerPage;

    /// <summary>
    /// When true (default), editable-content slides take the size of the first source page, so text and shapes keep their source sizes.
    /// When false, or when PowerPoint does not allow the size (1 to 56 inches on each side), the longer side becomes 10 inches.
    /// </summary>
    public bool KeepSourcePageSize { get; set; } = true;

    /// <summary>Maximum body rows to import per detected table. Null imports all rows; a value must be positive.</summary>
    public int? MaxRows { get; set; }

    /// <summary>
    /// How tables split across adjacent pages are recognized and merged by the editable-table import. Defaults to the values of
    /// <see cref="OfficeIMO.Pdf.PdfLogicalTableContinuationOptions"/>, except that repeated body rows are kept and any compatible
    /// continuation is merged (<see cref="OfficeIMO.Pdf.PdfLogicalTableContinuationOptions.MinConfidence"/> 0). Its <see cref="OfficeIMO.Pdf.PdfLogicalTableContinuationOptions.MaxRows"/>
    /// must stay 0; limit rows with <see cref="MaxRows"/>.
    /// </summary>
    public OfficeIMO.Pdf.PdfLogicalTableContinuationOptions TableContinuation {
        get => _tableContinuation;
        set => _tableContinuation = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Maximum body rows written to one PowerPoint slide. Null keeps all imported rows on one slide; a value must be positive.</summary>
    public int? MaxRowsPerSlide { get; set; }

    /// <summary>Maximum columns written to one PowerPoint slide. Null keeps all columns on one slide; a value must be positive.</summary>
    public int? MaxColumnsPerSlide { get; set; }

    /// <summary>
    /// PowerPoint table style applied to imported tables.
    /// </summary>
    public PptCore.PowerPointTableStylePreset TableStyle { get; set; } = PptCore.PowerPointTableStylePreset.Default;

    /// <summary>
    /// When true, a slide title describing the source PDF page and table is added above each imported table.
    /// </summary>
    public bool IncludeSourceTitles { get; set; } = true;

    /// <summary>
    /// When true, inferred column names are written as a PowerPoint table header row.
    /// </summary>
    public bool IncludeColumnHeaderRows { get; set; } = true;

    /// <summary>
    /// When true, banded row styling is enabled on imported tables.
    /// </summary>
    public bool BandedRows { get; set; } = true;

    /// <summary>
    /// When true, body cells in inferred numeric PDF columns are right-aligned in the generated PowerPoint tables.
    /// </summary>
    public bool AlignNumericColumns { get; set; } = true;

    /// <summary>
    /// Left position of each imported table.
    /// </summary>
    public OfficeLength TableLeft { get; set; } = OfficeLength.Inches(0.5);

    /// <summary>
    /// Top position of each imported table.
    /// </summary>
    public OfficeLength TableTop { get; set; } = OfficeLength.Inches(1.5);

    /// <summary>
    /// Width of each imported table.
    /// </summary>
    public OfficeLength TableWidth { get; set; } = OfficeLength.Emus(11277600);

    /// <summary>
    /// Height of each imported table.
    /// </summary>
    public OfficeLength TableHeight { get; set; } = OfficeLength.Emus(4876800);

    /// <summary>
    /// Slide title text written when no tables are detected, keeping the produced presentation meaningful.
    /// </summary>
    public string EmptyPresentationTitle { get; set; } = "PDF Tables";

    /// <summary>
    /// Slide body text written when no tables are detected.
    /// </summary>
    public string EmptyPresentationMessage { get; set; } = "No PDF tables detected.";

    /// <summary>Creates an independent copy of these settings, including nested options. Never validates.</summary>
    public PdfPowerPointExportOptions Clone() => (PdfPowerPointExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new PdfPowerPointExportOptions {
            Mode = Mode,
            ReadOptions = ReadOptions.Clone(),
            PageImages = PageImages.Clone(),
            MaxPages = MaxPages,
            MaxEditableObjectsPerPage = MaxEditableObjectsPerPage,
            KeepSourcePageSize = KeepSourcePageSize,
            MaxRows = MaxRows,
            TableContinuation = CopyTableContinuation(TableContinuation, TableContinuation.MaxRows),
            MaxRowsPerSlide = MaxRowsPerSlide,
            MaxColumnsPerSlide = MaxColumnsPerSlide,
            TableStyle = TableStyle,
            IncludeSourceTitles = IncludeSourceTitles,
            IncludeColumnHeaderRows = IncludeColumnHeaderRows,
            BandedRows = BandedRows,
            AlignNumericColumns = AlignNumericColumns,
            TableLeft = TableLeft,
            TableTop = TableTop,
            TableWidth = TableWidth,
            TableHeight = TableHeight,
            EmptyPresentationTitle = EmptyPresentationTitle,
            EmptyPresentationMessage = EmptyPresentationMessage,
            ForOpenDocument = ForOpenDocument
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("PowerPoint");
        if (Progress != null) throw new ArgumentException("PDF to PowerPoint conversion reports no progress, so Progress must stay null.", nameof(Progress));
#pragma warning disable CA2263 // Generic Enum.IsDefined is unavailable on netstandard2.0.
        if (!Enum.IsDefined(typeof(PowerPointPdfImportMode), Mode)) throw new ArgumentOutOfRangeException(nameof(Mode));
#pragma warning restore CA2263
        if (MaxPages < 1) throw new ArgumentOutOfRangeException(nameof(MaxPages), MaxPages, "The page limit must be positive.");
        if (MaxEditableObjectsPerPage < 1) {
            throw new ArgumentOutOfRangeException(nameof(MaxEditableObjectsPerPage), MaxEditableObjectsPerPage, "The editable object limit must be positive.");
        }
        if (MaxRows is < 1) throw new ArgumentOutOfRangeException(nameof(MaxRows), MaxRows, "The row limit must be positive; use null to import all rows.");
        if (MaxRowsPerSlide is < 1) throw new ArgumentOutOfRangeException(nameof(MaxRowsPerSlide), MaxRowsPerSlide, "The per-slide row limit must be positive; use null for no limit.");
        if (MaxColumnsPerSlide is < 1) throw new ArgumentOutOfRangeException(nameof(MaxColumnsPerSlide), MaxColumnsPerSlide, "The per-slide column limit must be positive; use null for no limit.");
        if (EmptyPresentationTitle == null) throw new ArgumentNullException(nameof(EmptyPresentationTitle));
        if (EmptyPresentationMessage == null) throw new ArgumentNullException(nameof(EmptyPresentationMessage));
        if (TableContinuation.MaxRows != 0) {
            throw new ArgumentException("Set MaxRows on PdfPowerPointExportOptions instead of TableContinuation.MaxRows.", nameof(TableContinuation));
        }
        OfficeIMO.Pdf.PdfLogicalTableContinuationOptions.Resolve(TableContinuation);
        PageImages.Validate();
        if (PageImages.Format is not (OfficeImageExportFormat.Png or OfficeImageExportFormat.Jpeg)) {
            throw new ArgumentException("Rendered pages are placed as pictures, so the page image format must be PNG or JPEG.", nameof(PageImages));
        }
        if (PageImages.PageSelector != null) {
            throw new ArgumentException("Select pages with ReadOptions.PageSelector instead of the page image selector.", nameof(PageImages));
        }
        if (PageImages.HasMaxOutputs) {
            throw new ArgumentException("Limit the rendered pages with MaxPages instead of the page image output limit.", nameof(PageImages));
        }
    }

    /// <summary>The copy an entry point works on: the shared settings apply to <see cref="PageImages"/> too, and the copy is validated.</summary>
    internal static PdfPowerPointExportOptions CreateEffective(PdfPowerPointExportOptions? options) {
        PdfPowerPointExportOptions effective = (options ?? new PdfPowerPointExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.PageImages);
        effective.Validate();
        return effective;
    }

    /// <summary>The continuation policy for one call, with this import's row limit.</summary>
    internal OfficeIMO.Pdf.PdfLogicalTableContinuationOptions CreateTableContinuation() =>
        CopyTableContinuation(TableContinuation, MaxRows ?? 0);

    private static OfficeIMO.Pdf.PdfLogicalTableContinuationOptions CopyTableContinuation(
        OfficeIMO.Pdf.PdfLogicalTableContinuationOptions source, int maxRows) => new OfficeIMO.Pdf.PdfLogicalTableContinuationOptions {
        MaxRows = maxRows,
        MergePageContinuations = source.MergePageContinuations,
        SuppressRepeatedBodyHeaderRows = source.SuppressRepeatedBodyHeaderRows,
        MaxSegmentsPerTable = source.MaxSegmentsPerTable,
        GeometryTolerance = source.GeometryTolerance,
        MinConfidence = source.MinConfidence
    };

    private static OfficeIMO.Pdf.PdfImageExportOptions CreateDefaultPageImages() => new OfficeIMO.Pdf.PdfImageExportOptions {
        Scale = DefaultPageImageScale,
        ContinueOnError = true
    };
}
