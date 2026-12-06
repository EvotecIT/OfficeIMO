using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

/// <summary>Defines how PDF content is reconstructed in PowerPoint.</summary>
public enum PowerPointPdfImportMode {
    /// <summary>Creates one high-fidelity rendered image slide per PDF page.</summary>
    VisualPages,
    /// <summary>Reconstructs detected tables as editable PowerPoint tables.</summary>
    EditableTables,
    /// <summary>Keeps a rendered visual page and overlays detected tables as editable PowerPoint tables.</summary>
    HybridVisualAndEditableTables,
    /// <summary>Reconstructs text, detected tables, safe vector primitives, and supported images as editable slide objects.</summary>
    EditableContent,
    /// <summary>
    /// Selects the richest safe projection available from the supplied source model. An opened PDF resolves to
    /// <see cref="EditableContent"/>; an already reduced logical PDF model resolves to <see cref="EditableTables"/>.
    /// </summary>
    Auto
}

/// <summary>
/// Options for importing PDF content into a PowerPoint presentation.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class PdfPowerPointExportOptions {
    internal PdfPowerPointExportOptions Snapshot() {
        var copy = (PdfPowerPointExportOptions)MemberwiseClone();
        copy.ReadOptions = ReadOptions?.Clone();
        copy.RenderFonts = RenderFonts.Clone();
        return copy;
    }

    /// <summary>Blocks conversion when fidelity loss is reported.</summary>
    public bool FailOnLoss { get; set; }

    /// <summary>Cancellation observed during page rendering and at page, slide, and table boundaries.</summary>
    internal CancellationToken CancellationToken { get; set; }

    /// <summary>Import strategy. Defaults to the richest safe projection available from the supplied source model.</summary>
    public PowerPointPdfImportMode Mode { get; set; } = PowerPointPdfImportMode.Auto;

    /// <summary>
    /// Canonical semantic read settings. The page selection also controls visual and hybrid imports.
    /// Null uses <see cref="OfficeIMO.Pdf.PdfLoadOptions"/>.
    /// When importing an already reconstructed logical result, only its page selection is applied.
    /// </summary>
    public OfficeIMO.Pdf.PdfLoadOptions? ReadOptions { get; set; }

    /// <summary>Raster resolution used by visual-page import.</summary>
    public double Dpi { get; set; } = 144D;

    /// <summary>Maximum pages processed by one import.</summary>
    public int MaxPages { get; set; } = 100;

    /// <summary>Maximum output pixels for one rendered PDF page.</summary>
    public long MaxPixelsPerPage { get; set; } = 64L * 1024L * 1024L;

    /// <summary>Maximum encoded PNG bytes retained for one rendered PDF page.</summary>
    public long MaxOutputBytesPerPage { get; set; } = 64L * 1024L * 1024L;

    /// <summary>Maximum aggregate encoded PNG bytes retained by visual-page import.</summary>
    public long MaxTotalOutputBytes { get; set; } = 256L * 1024L * 1024L;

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
    /// Caller-supplied deterministic fonts used by visual and hybrid page rasterization when the
    /// source PDF does not contain a supported embedded font program.
    /// </summary>
    public OfficeIMO.Drawing.OfficeFontFaceCollection RenderFonts { get; set; } = new();

    /// <summary>Optional text shaper used by visual and hybrid page rasterization.</summary>
    public OfficeIMO.Drawing.IOfficeTextShapingProvider? TextShapingProvider { get; set; }

    /// <summary>Optional BCP 47 language hint passed to <see cref="TextShapingProvider"/>.</summary>
    public string? TextShapingLanguage { get; set; }

    /// <summary>Maximum editable text boxes, vector shapes, images, and tables created for one source page.</summary>
    public int MaxEditableObjectsPerPage { get; set; } = 5_000;

    /// <summary>
    /// Maximum body rows to import per detected table. Values less than or equal to zero import all rows.
    /// </summary>
    public int MaxRows { get; set; }

    /// <summary>When true, adjacent page-edge table segments with compatible geometry and schema are reconstructed as one logical table.</summary>
    public bool MergePageContinuations { get; set; } = true;

    /// <summary>
    /// When true, identical header-like body prefixes on every merged segment are treated as repeated header rows and suppressed.
    /// </summary>
    public bool SuppressRepeatedBodyHeaderRows { get; set; }

    /// <summary>Maximum adjacent PDF table segments that may be combined into one logical table.</summary>
    public int MaximumContinuationSegments { get; set; } = 64;

    /// <summary>Maximum per-column geometry difference, in PDF points, allowed for a page continuation.</summary>
    public double ContinuationGeometryTolerancePoints { get; set; } = 4D;

    /// <summary>
    /// Maximum body rows written to one PowerPoint slide. Values less than or equal to zero keep all imported rows on one slide.
    /// </summary>
    public int MaxRowsPerSlide { get; set; }

    /// <summary>
    /// Maximum columns written to one PowerPoint slide. Values less than or equal to zero keep all columns on one slide.
    /// </summary>
    public int MaxColumnsPerSlide { get; set; }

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
    /// Left position of each imported table in EMUs.
    /// </summary>
    public long TableLeft { get; set; } = 457200L;

    /// <summary>
    /// Top position of each imported table in EMUs.
    /// </summary>
    public long TableTop { get; set; } = 1371600L;

    /// <summary>
    /// Width of each imported table in EMUs.
    /// </summary>
    public long TableWidth { get; set; } = 11277600L;

    /// <summary>
    /// Height of each imported table in EMUs.
    /// </summary>
    public long TableHeight { get; set; } = 4876800L;

    /// <summary>
    /// Slide title text written when no tables are detected, keeping the produced presentation meaningful.
    /// </summary>
    public string EmptyPresentationTitle { get; set; } = "PDF Tables";

    /// <summary>
    /// Slide body text written when no tables are detected.
    /// </summary>
    public string EmptyPresentationMessage { get; set; } = "No PDF tables detected.";
}
