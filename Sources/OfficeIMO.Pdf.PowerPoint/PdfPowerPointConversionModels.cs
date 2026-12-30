using PptCore = OfficeIMO.PowerPoint;

namespace OfficeIMO.Pdf.PowerPoint;

/// <summary>Describes one PDF page projected onto a PowerPoint slide.</summary>
public sealed class PdfPowerPointVisualPageEntry {
    internal PdfPowerPointVisualPageEntry(OfficeIMO.Pdf.PdfPageRenderResult render, int slideIndex) {
        PageNumber = render.PageNumber;
        SlideIndex = slideIndex;
        Succeeded = render.Succeeded;
        PixelWidth = render.Width;
        PixelHeight = render.Height;
        Diagnostics = Array.AsReadOnly(render.Diagnostics.ToArray());
        CapabilityDiagnostics = Array.AsReadOnly(render.CapabilityDiagnostics.ToArray());
    }

    /// <summary>One-based source PDF page number.</summary>
    public int PageNumber { get; }
    /// <summary>Zero-based destination slide index.</summary>
    public int SlideIndex { get; }
    /// <summary>Whether the managed renderer produced page image bytes.</summary>
    public bool Succeeded { get; }
    /// <summary>Rendered page width in pixels.</summary>
    public int PixelWidth { get; }
    /// <summary>Rendered page height in pixels.</summary>
    public int PixelHeight { get; }
    /// <summary>Human-readable render diagnostics.</summary>
    public IReadOnlyList<string> Diagnostics { get; }
    /// <summary>Typed managed-renderer capability diagnostics.</summary>
    public IReadOnlyList<OfficeIMO.Pdf.PdfRenderCapabilityDiagnostic> CapabilityDiagnostics { get; }
}

/// <summary>
/// Describes one logical PDF table imported into a PowerPoint slide.
/// </summary>
public sealed class PdfPowerPointTableImportEntry {
    internal PdfPowerPointTableImportEntry(
        int pageIndex,
        int pageNumber,
        int tableIndex,
        string detectionKind,
        int slideIndex,
        int segmentIndex,
        int segmentCount,
        int rowStartIndex,
        int columnStartIndex,
        int sourceColumnCount,
        int columnCount,
        int rowCount,
        int totalRowCount,
        bool truncated,
        bool headerRowIncluded,
        IReadOnlyList<int>? sourcePageNumbers = null,
        int sourceTableCount = 1,
        int suppressedRepeatedHeaderRows = 0,
        int additionalHeaderRowCount = 0) {
        PageIndex = pageIndex;
        PageNumber = pageNumber;
        TableIndex = tableIndex;
        DetectionKind = detectionKind ?? string.Empty;
        SlideIndex = slideIndex;
        SegmentIndex = segmentIndex;
        SegmentCount = segmentCount;
        RowStartIndex = rowStartIndex;
        ColumnStartIndex = columnStartIndex;
        SourceColumnCount = sourceColumnCount;
        ColumnCount = columnCount;
        RowCount = rowCount;
        TotalRowCount = totalRowCount;
        Truncated = truncated;
        HeaderRowIncluded = headerRowIncluded;
        SourcePageNumbers = Array.AsReadOnly((sourcePageNumbers ?? new[] { pageNumber }).ToArray());
        SourceTableCount = sourceTableCount;
        SuppressedRepeatedHeaderRows = suppressedRepeatedHeaderRows;
        AdditionalHeaderRowCount = additionalHeaderRowCount;
    }

    /// <summary>Zero-based page index within the selected logical page collection.</summary>
    public int PageIndex { get; }

    /// <summary>One-based source page number from the PDF document.</summary>
    public int PageNumber { get; }

    /// <summary>Zero-based table index within the source logical PDF page.</summary>
    public int TableIndex { get; }

    /// <summary>Detection heuristic that produced the imported table.</summary>
    public string DetectionKind { get; }

    /// <summary>Zero-based slide index where the table was written.</summary>
    public int SlideIndex { get; }

    /// <summary>Zero-based segment index for this source PDF table.</summary>
    public int SegmentIndex { get; }

    /// <summary>Total number of PowerPoint slide segments produced for this source PDF table.</summary>
    public int SegmentCount { get; }

    /// <summary>Zero-based body row index where this slide segment starts in the normalized PDF table.</summary>
    public int RowStartIndex { get; }

    /// <summary>Zero-based column index where this slide segment starts in the normalized PDF table.</summary>
    public int ColumnStartIndex { get; }

    /// <summary>Total detected source columns before any per-slide column split was applied.</summary>
    public int SourceColumnCount { get; }

    /// <summary>Number of imported columns.</summary>
    public int ColumnCount { get; }

    /// <summary>Number of body rows written to PowerPoint.</summary>
    public int RowCount { get; }

    /// <summary>Total body rows detected before any row cap was applied.</summary>
    public int TotalRowCount { get; }

    /// <summary>True when imported rows were truncated by the configured row cap.</summary>
    public bool Truncated { get; }

    /// <summary>True when a column-header row was written above the imported body rows.</summary>
    public bool HeaderRowIncluded { get; }

    /// <summary>One-based PDF page numbers contributing rows to this imported table.</summary>
    public IReadOnlyList<int> SourcePageNumbers { get; }

    /// <summary>Number of page-level table segments combined into this logical table.</summary>
    public int SourceTableCount { get; }

    /// <summary>Number of repeated continuation header rows omitted from body data.</summary>
    public int SuppressedRepeatedHeaderRows { get; }

    /// <summary>Number of repeated header rows appended to primary header labels.</summary>
    public int AdditionalHeaderRowCount { get; }
}

/// <summary>Describes editable objects reconstructed for one source PDF page.</summary>
public sealed class PdfPowerPointEditablePageEntry {
    internal PdfPowerPointEditablePageEntry(
        int pageNumber,
        int slideIndex,
        int textBoxCount,
        int tableCount,
        int shapeCount,
        int imageCount,
        int omittedTextCount,
        int omittedTableCount,
        int omittedVectorCount,
        int omittedImageCount) {
        PageNumber = pageNumber;
        SlideIndex = slideIndex;
        TextBoxCount = textBoxCount;
        TableCount = tableCount;
        ShapeCount = shapeCount;
        ImageCount = imageCount;
        OmittedTextCount = omittedTextCount;
        OmittedTableCount = omittedTableCount;
        OmittedVectorCount = omittedVectorCount;
        OmittedImageCount = omittedImageCount;
    }

    /// <summary>One-based source PDF page number.</summary>
    public int PageNumber { get; }
    /// <summary>Zero-based primary destination slide index.</summary>
    public int SlideIndex { get; }
    /// <summary>Editable text boxes created from non-table PDF text blocks.</summary>
    public int TextBoxCount { get; }
    /// <summary>Native PowerPoint tables created on the primary slide.</summary>
    public int TableCount { get; }
    /// <summary>Safe vector primitives reconstructed as PowerPoint shapes.</summary>
    public int ShapeCount { get; }
    /// <summary>Supported source image placements retained as separate pictures.</summary>
    public int ImageCount { get; }
    /// <summary>Text blocks omitted because the configured editable object limit was reached.</summary>
    public int OmittedTextCount { get; }
    /// <summary>Table segments omitted because the configured editable object limit was reached.</summary>
    public int OmittedTableCount { get; }
    /// <summary>Vector primitives that could not be represented safely as PowerPoint shapes.</summary>
    public int OmittedVectorCount { get; }
    /// <summary>Image resources or placements that could not be represented safely as PowerPoint pictures.</summary>
    public int OmittedImageCount { get; }
    /// <summary>Whether this page omitted supported semantic object categories.</summary>
    public bool HasOmittedContent =>
        OmittedTextCount > 0 ||
        OmittedTableCount > 0 ||
        OmittedVectorCount > 0 ||
        OmittedImageCount > 0;
}

/// <summary>Reports a PDF-to-PowerPoint conversion in visual, hybrid, table, or editable-content mode.</summary>
public sealed class PdfPowerPointConversionReport : OfficeConversionReport {
    private readonly bool _hasOmittedPageContent;

    internal PdfPowerPointConversionReport(
        IReadOnlyList<PdfPowerPointTableImportEntry> entries,
        OfficeIMO.Pdf.PdfTableExtractionScopeReport sourceScope,
        IReadOnlyList<OfficeIMO.Pdf.PdfLogicalPage>? pages = null) {
        Mode = PowerPointPdfImportMode.EditableTables;
        TableEntries = Array.AsReadOnly((entries ?? throw new ArgumentNullException(nameof(entries))).ToArray());
        SourceScope = sourceScope ?? throw new ArgumentNullException(nameof(sourceScope));
        VisualPages = Array.Empty<PdfPowerPointVisualPageEntry>();
        EditablePages = Array.Empty<PdfPowerPointEditablePageEntry>();
        _hasOmittedPageContent = SourceScope.HasOmittedPageContent;
        var warnings = new List<OfficeIMO.Pdf.PdfConversionWarning>(CreateProjectionWarnings(SourceScope, failedVisualScope: null, hasFailedVisualPages: false));
        AddSkippedBorderWarnings(warnings, pages);
        Warnings = warnings.AsReadOnly();
    }

    internal PdfPowerPointConversionReport(
        IReadOnlyList<PdfPowerPointVisualPageEntry> visualPages,
        OfficeIMO.Pdf.PdfDocumentInfo sourceInfo,
        OfficeIMO.Pdf.PdfOptionalContentUsageSummary optionalContentUsage) {
        Mode = PowerPointPdfImportMode.VisualPages;
        TableEntries = Array.Empty<PdfPowerPointTableImportEntry>();
        VisualPages = Array.AsReadOnly((visualPages ?? throw new ArgumentNullException(nameof(visualPages))).ToArray());
        EditablePages = Array.Empty<PdfPowerPointEditablePageEntry>();
        Warnings = CreateVisualPageWarnings(VisualPages, sourceInfo ?? throw new ArgumentNullException(nameof(sourceInfo)), optionalContentUsage);
        _hasOmittedPageContent = Warnings.Any(static warning => warning.LossKind == OfficeConversionLossKind.Omission);
    }

    internal PdfPowerPointConversionReport(
        IReadOnlyList<PdfPowerPointTableImportEntry> entries,
        IReadOnlyList<PdfPowerPointVisualPageEntry> visualPages,
        OfficeIMO.Pdf.PdfTableExtractionScopeReport sourceScope,
        OfficeIMO.Pdf.PdfTableExtractionScopeReport failedVisualScope,
        IReadOnlyList<OfficeIMO.Pdf.PdfLogicalPage>? pages = null) {
        Mode = PowerPointPdfImportMode.HybridVisualAndEditableTables;
        TableEntries = Array.AsReadOnly((entries ?? throw new ArgumentNullException(nameof(entries))).ToArray());
        VisualPages = Array.AsReadOnly((visualPages ?? throw new ArgumentNullException(nameof(visualPages))).ToArray());
        EditablePages = Array.Empty<PdfPowerPointEditablePageEntry>();
        SourceScope = sourceScope ?? throw new ArgumentNullException(nameof(sourceScope));
        ArgumentNullException.ThrowIfNull(failedVisualScope);
        bool hasFailedVisualPages = VisualPages.Any(static page => !page.Succeeded);
        _hasOmittedPageContent = SourceScope.DocumentActionCount > 0 ||
            SourceScope.PageActionCount > 0 ||
            SourceScope.UnplacedFormFieldCount > 0 ||
            SourceScope.HasAcroFormXfa ||
            SourceScope.OutlineCount > 0 ||
            SourceScope.AttachmentCount > 0 ||
            SourceScope.HasTaggedContent ||
            SourceScope.HasSourceSecurityState ||
            SourceScope.PageLabelCount > 0 ||
            SourceScope.HasDocumentMetadata ||
            hasFailedVisualPages && failedVisualScope.HasOmittedPageContent;
        var warnings = new List<OfficeIMO.Pdf.PdfConversionWarning>(CreateProjectionWarnings(
            SourceScope,
            failedVisualScope,
            hasFailedVisualPages));
        AddRendererWarnings(warnings, VisualPages);
        AddSkippedBorderWarnings(warnings, pages);
        Warnings = warnings.AsReadOnly();
    }

    internal static void AddSkippedBorderWarnings(ICollection<OfficeIMO.Pdf.PdfConversionWarning> warnings, IReadOnlyList<OfficeIMO.Pdf.PdfLogicalPage>? pages) {
        if (pages is null) return;
        foreach (OfficeIMO.Pdf.PdfLogicalPage page in pages) {
            if (OfficeIMO.Pdf.PdfLogicalPage.DescribeSkippedTableBorders(new[] { page }) is not { } skippedBorders) continue;
            warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                OfficeIMO.Pdf.PdfLogicalPage.SkippedTableBordersCode,
                "PDF page " + page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                skippedBorders,
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Approximation));
        }
    }

    internal PdfPowerPointConversionReport(
        IReadOnlyList<PdfPowerPointEditablePageEntry> editablePages,
        IReadOnlyList<PdfPowerPointTableImportEntry> tableEntries,
        OfficeIMO.Pdf.PdfTableExtractionScopeReport sourceScope,
        IReadOnlyList<OfficeIMO.Pdf.PdfConversionWarning> warnings) {
        Mode = PowerPointPdfImportMode.EditableContent;
        EditablePages = Array.AsReadOnly((editablePages ?? throw new ArgumentNullException(nameof(editablePages))).ToArray());
        TableEntries = Array.AsReadOnly((tableEntries ?? throw new ArgumentNullException(nameof(tableEntries))).ToArray());
        SourceScope = sourceScope ?? throw new ArgumentNullException(nameof(sourceScope));
        VisualPages = Array.Empty<PdfPowerPointVisualPageEntry>();
        Warnings = Array.AsReadOnly((warnings ?? throw new ArgumentNullException(nameof(warnings))).ToArray());
        _hasOmittedPageContent = EditablePages.Any(static page => page.HasOmittedContent)
            || Warnings.Any(static warning =>
                warning.Severity != OfficeDiagnosticSeverity.Information
                && warning.Details.TryGetValue("Disposition", out string? disposition)
                && string.Equals(disposition, "Omitted", StringComparison.Ordinal));
    }

    /// <summary>Gets the conversion strategy used for this operation.</summary>
    public PowerPointPdfImportMode Mode { get; }

    /// <summary>Gets a snapshot of imported table segment metadata.</summary>
    public IReadOnlyList<PdfPowerPointTableImportEntry> TableEntries { get; }

    /// <summary>Gets a snapshot of visual page-to-slide mappings.</summary>
    public IReadOnlyList<PdfPowerPointVisualPageEntry> VisualPages { get; }

    /// <summary>Gets editable object counts for semantic page projections.</summary>
    public IReadOnlyList<PdfPowerPointEditablePageEntry> EditablePages { get; }

    /// <summary>Gets source-page content that was outside this table-only import.</summary>
    public OfficeIMO.Pdf.PdfTableExtractionScopeReport? SourceScope { get; }

    /// <summary>Gets typed warnings for source content that is not editable in the selected projection.</summary>
    public IReadOnlyList<OfficeIMO.Pdf.PdfConversionWarning> Warnings { get; }

    /// <summary>Gets category-preserving projection diagnostics.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics {
        get {
            var diagnostics = Warnings.Select(static warning => warning.ToFidelityDiagnostic()).ToList();
            if (TableEntries.Any(static entry => entry.Truncated)) {
                diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                    "pdf-powerpoint-tables-truncated",
                    global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                    "One or more detected PDF tables were truncated by configured projection limits.",
                    null,
                    "OfficeIMO.Pdf.PowerPoint",
                    OfficeConversionLossKind.Omission));
            }
            if (EditablePages.Any(static page => page.HasOmittedContent)) {
                diagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                    "pdf-powerpoint-editable-content-omitted",
                    global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                    "One or more supported PDF objects were omitted from editable slide projection.",
                    null,
                    "OfficeIMO.Pdf.PowerPoint",
                    OfficeConversionLossKind.Omission));
            }
            return diagnostics.AsReadOnly();
        }
    }

    /// <summary>Gets whether the source contained page or document content omitted by the selected projection.</summary>
    public bool HasOmittedPageContent => _hasOmittedPageContent;

    /// <summary>Gets whether source content exists outside editable table overlays, even when retained in the hybrid visual layer.</summary>
    public bool HasNonEditablePageContent => SourceScope?.HasOmittedPageContent == true;

    /// <summary>Gets whether the selected projection omitted, truncated, simplified, or failed to render source content.</summary>
    public override bool HasLoss =>
        _hasOmittedPageContent ||
        TableEntries.Any(static entry => entry.Truncated) ||
        EditablePages.Any(static page => page.HasOmittedContent) ||
        Warnings.Any(static warning => warning.LossKind != OfficeConversionLossKind.None) ||
        VisualPages.Any(static page =>
            !page.Succeeded ||
            page.CapabilityDiagnostics.Any(static diagnostic =>
                diagnostic.LossKind != OfficeConversionLossKind.None));

    private static IReadOnlyList<OfficeIMO.Pdf.PdfConversionWarning> CreateVisualPageWarnings(
        IReadOnlyList<PdfPowerPointVisualPageEntry> visualPages,
        OfficeIMO.Pdf.PdfDocumentInfo sourceInfo,
        OfficeIMO.Pdf.PdfOptionalContentUsageSummary optionalContentUsage) {
        var warnings = new List<OfficeIMO.Pdf.PdfConversionWarning> {
            new(
                "OfficeIMO.Pdf.PowerPoint",
                "PdfVisualPageSlidesNotEditable",
                "Slide content",
                "Each PDF page is retained as one page-sized image. Text, shapes, charts, and tables are not editable PowerPoint objects in this mode.",
                OfficeDiagnosticSeverity.Information,
                OfficeConversionLossKind.Approximation,
                details: new Dictionary<string, string> {
                    ["Disposition"] = "VisualOnly",
                    ["construct"] = "Visual page slides"
                })
        };
        int[] selectedPageNumbers = visualPages.Select(static page => page.PageNumber).ToArray();
        int documentActionCount = OfficeIMO.Pdf.PdfPageRangeObjectFilter.CountDocumentActionsByPageNumbers(
            sourceInfo,
            selectedPageNumbers);
        AddDocumentOmissionWarning(warnings, "pdf-document-actions-not-reconstructed", "Document actions",
            documentActionCount, "document open and catalog actions");
        AddDocumentOmissionWarning(warnings, "pdf-form-definitions-not-reconstructed", "Form definitions",
            sourceInfo.FormFields.Count(static field => field.HasUnplacedContent) + (sourceInfo.HasAcroFormXfa ? 1 : 0),
            "form definitions not attached to a page and XFA content");
        AddDocumentOmissionWarning(warnings, "pdf-outlines-not-reconstructed", "Outlines",
            CountSelectedOutlineEntries(sourceInfo, visualPages), "outline navigation hierarchies");
        AddDocumentOmissionWarning(warnings, "pdf-attachments-not-reconstructed", "Attachments",
            sourceInfo.AttachmentCount, "embedded attachments");
        AddDocumentOmissionWarning(warnings, "pdf-tagged-structure-not-reconstructed", "Tagged structure",
            sourceInfo.HasTaggedContent ? 1 : 0, "tagged accessibility structure");
        AddDocumentOmissionWarning(warnings, "pdf-source-security-not-reconstructed", "Document security",
            sourceInfo.HasSecurityState ? 1 : 0, "encryption, signature, permission, or revision state");
        AddDocumentOmissionWarning(warnings, "pdf-page-labels-not-reconstructed", "Page labels",
            CountSelectedPageLabelRules(sourceInfo.PageLabels, visualPages),
            "page-label rules");
        AddDocumentOmissionWarning(warnings, "pdf-metadata-not-reconstructed", "Document metadata",
            sourceInfo.Properties.HasContent || sourceInfo.HasXmpMetadata ? 1 : 0,
            "document metadata");
        AddDocumentOmissionWarning(warnings, "pdf-optional-content-groups-flattened", "Optional content",
            optionalContentUsage.PagesWithUsage,
            "optional-content layer controls");
        if (!optionalContentUsage.IsComplete && sourceInfo.HasOptionalContent) {
            warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-optional-content-usage-inspection-inconclusive",
                "Optional content",
                "Optional-content usage could not be fully inspected for the selected PDF pages. Any selected layer controls are flattened into visual PowerPoint page images.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Approximation));
        }
        var selectedPageNumberSet = new HashSet<int>(selectedPageNumbers);
        foreach (OfficeIMO.Pdf.PdfPageInfo page in sourceInfo.Pages) {
            if (!selectedPageNumberSet.Contains(page.PageNumber)) continue;
            string source = "PDF page " + page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
            AddDocumentOmissionWarning(warnings, "pdf-links-not-reconstructed", source + "/Links",
                Math.Max(page.LinkAnnotations.Count, page.Annotations.Count(static annotation =>
                    string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase))), "interactive links");
            AddDocumentOmissionWarning(warnings, "pdf-form-widgets-not-reconstructed", source + "/Forms",
                Math.Max(page.FormWidgets.Count, page.Annotations.Count(static annotation =>
                    string.Equals(annotation.Subtype, "Widget", StringComparison.OrdinalIgnoreCase))), "interactive form widgets");
            AddDocumentOmissionWarning(warnings, "pdf-annotations-not-reconstructed", source + "/Annotations",
                page.Annotations.Count(static annotation =>
                    !string.Equals(annotation.Subtype, "Link", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(annotation.Subtype, "Widget", StringComparison.OrdinalIgnoreCase)),
                "non-link annotations");
            AddDocumentOmissionWarning(warnings, "pdf-page-actions-not-reconstructed", source + "/Actions",
                page.PageActions.Count, "page actions");
        }
        foreach (PdfPowerPointVisualPageEntry page in visualPages) {
            if (page.Succeeded) continue;
            AddDocumentOmissionWarning(warnings, "pdf-visual-page-render-failed",
                "PDF page " + page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                1, "page pixels after a failed render");
        }
        AddRendererWarnings(warnings, visualPages);
        return warnings.AsReadOnly();
    }

    private static int CountSelectedPageLabelRules(
        IReadOnlyList<OfficeIMO.Pdf.PdfPageLabel> labels,
        IReadOnlyList<PdfPowerPointVisualPageEntry> visualPages) {
        int count = 0;
        for (int index = 0; index < labels.Count; index++) {
            int first = labels[index].StartPageNumber;
            int afterLast = index + 1 < labels.Count ? labels[index + 1].StartPageNumber : int.MaxValue;
            if (visualPages.Any(page => page.PageNumber >= first && page.PageNumber < afterLast)) count++;
        }
        return count;
    }

    private static int CountSelectedOutlineEntries(
        OfficeIMO.Pdf.PdfDocumentInfo sourceInfo,
        IReadOnlyList<PdfPowerPointVisualPageEntry> visualPages) {
        int count = OfficeIMO.Pdf.PdfPageRangeObjectFilter.CountOutlinesByPageNumbers(
            sourceInfo.Bookmarks,
            visualPages.Select(static page => page.PageNumber).ToArray());
        return count == 0 && sourceInfo.Bookmarks.Count == 0 && sourceInfo.HasBookmarks ? 1 : count;
    }

    private static void AddRendererWarnings(
        ICollection<OfficeIMO.Pdf.PdfConversionWarning> warnings,
        IReadOnlyList<PdfPowerPointVisualPageEntry> visualPages) {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        for (int pageIndex = 0; pageIndex < visualPages.Count; pageIndex++) {
            PdfPowerPointVisualPageEntry page = visualPages[pageIndex];
            for (int diagnosticIndex = 0; diagnosticIndex < page.CapabilityDiagnostics.Count; diagnosticIndex++) {
                OfficeIMO.Pdf.PdfRenderCapabilityDiagnostic diagnostic = page.CapabilityDiagnostics[diagnosticIndex];
                string key = page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture) + "\0" + diagnostic.Code + "\0" + diagnostic.Subject;
                if (!seen.Add(key)) continue;
                warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
                    "OfficeIMO.Pdf.PowerPoint",
                    diagnostic.Code,
                    "PDF page " + page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    diagnostic.Message,
                    diagnostic.SupportLevel == OfficeIMO.Pdf.PdfRenderSupportLevel.Unsupported
                        ? OfficeDiagnosticSeverity.Warning
                        : OfficeDiagnosticSeverity.Information,
                    diagnostic.LossKind,
                    details: new Dictionary<string, string> {
                        ["pageNumber"] = page.PageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        ["construct"] = diagnostic.Capability.Feature,
                        ["supportLevel"] = diagnostic.SupportLevel.ToString()
                    }));
            }
        }
    }

    /// <summary>Throws when the conversion reported possible content loss.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("PDF-to-PowerPoint conversion reported possible content loss.", this);

    private static IReadOnlyList<OfficeIMO.Pdf.PdfConversionWarning> CreateProjectionWarnings(
        OfficeIMO.Pdf.PdfTableExtractionScopeReport scope,
        OfficeIMO.Pdf.PdfTableExtractionScopeReport? failedVisualScope,
        bool hasFailedVisualPages) {
        var warnings = new List<OfficeIMO.Pdf.PdfConversionWarning>();
        bool hasVisualLayer = failedVisualScope != null;
        AddProjectionWarning(warnings, "pdf-text-not-editable", "Text", scope.NonTableTextBlockCount,
            failedVisualScope?.NonTableTextBlockCount ?? scope.NonTableTextBlockCount, hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "non-table text blocks");
        AddProjectionWarning(warnings, "pdf-images-not-editable", "Images", scope.ImageCount,
            failedVisualScope?.ImageCount ?? scope.ImageCount, hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "images");
        AddProjectionWarning(warnings, "pdf-vectors-not-editable", "Vectors", scope.VectorPrimitiveCount,
            failedVisualScope?.VectorPrimitiveCount ?? scope.VectorPrimitiveCount, hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "vector primitives");
        AddProjectionWarning(warnings, "pdf-navigation-not-editable", "Navigation", scope.LinkCount,
            failedVisualScope?.LinkCount ?? scope.LinkCount,
            hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "links", visualOnlyLossKind: OfficeConversionLossKind.Approximation);
        AddDocumentOmissionWarning(warnings, "pdf-page-actions-not-reconstructed", "Page actions",
            scope.PageActionCount, "page open and close actions");
        if (scope.DocumentActionCount > 0) {
            warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-document-actions-not-reconstructed",
                "Document actions",
                "PDF catalog and document-open actions are not reconstructed in PowerPoint output.",
                OfficeDiagnosticSeverity.Warning,
                OfficeConversionLossKind.Omission,
                details: new Dictionary<string, string> {
                    ["Count"] = scope.DocumentActionCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["CatalogActionCount"] = scope.CatalogActionCount.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    ["HasOpenAction"] = scope.HasOpenAction ? "true" : "false",
                    ["Disposition"] = "Omitted"
                }));
        }
        AddProjectionWarning(warnings, "pdf-forms-and-controls-not-editable", "Forms", scope.FormWidgetCount,
            failedVisualScope?.FormWidgetCount ?? scope.FormWidgetCount, hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "forms and interactive controls", visualOnlyLossKind: OfficeConversionLossKind.Approximation);
        AddDocumentOmissionWarning(warnings, "pdf-form-definitions-not-reconstructed", "Form definitions",
            scope.UnplacedFormFieldCount + (scope.HasAcroFormXfa ? 1 : 0),
            "form definitions not attached to a page and XFA content");
        AddDocumentOmissionWarning(warnings, "pdf-outlines-not-reconstructed", "Outlines",
            scope.OutlineCount, "outline navigation entries");
        AddDocumentOmissionWarning(warnings, "pdf-attachments-not-reconstructed", "Attachments",
            scope.AttachmentCount, "embedded attachments");
        AddDocumentOmissionWarning(warnings, "pdf-tagged-structure-not-reconstructed", "Tagged structure",
            scope.HasTaggedContent ? 1 : 0, "tagged accessibility structure");
        AddDocumentOmissionWarning(warnings, "pdf-source-security-not-reconstructed", "Document security",
            scope.HasSourceSecurityState ? 1 : 0, "encryption, signature, permission, or revision state");
        AddDocumentOmissionWarning(warnings, "pdf-page-labels-not-reconstructed", "Page labels",
            scope.PageLabelCount, "page-label rules");
        AddDocumentOmissionWarning(warnings, "pdf-metadata-not-reconstructed", "Document metadata",
            scope.HasDocumentMetadata ? 1 : 0, "document metadata");
        AddProjectionWarning(warnings, "pdf-annotations-not-editable", "Annotations", scope.AnnotationCount,
            failedVisualScope?.AnnotationCount ?? scope.AnnotationCount, hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "annotations", visualOnlyLossKind: OfficeConversionLossKind.Approximation);
        AddProjectionWarning(warnings, "pdf-groups-not-editable", "Groups", scope.PagesWithOptionalContent,
            failedVisualScope?.PagesWithOptionalContent ?? scope.PagesWithOptionalContent,
            hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "pages using optional content", visualOnlyLossKind: OfficeConversionLossKind.Approximation);
        AddProjectionWarning(warnings, "pdf-animations-not-editable", "Animations", scope.InteractiveMediaAnnotationCount,
            failedVisualScope?.InteractiveMediaAnnotationCount ?? scope.InteractiveMediaAnnotationCount,
            hasVisualLayer, hasFailedVisualPages, pageCorrelationAvailable: true,
            description: "interactive media and animations", visualOnlyLossKind: OfficeConversionLossKind.Approximation);
        if (scope.AnalysisTruncated) {
            ProjectionDisposition disposition = failedVisualScope == null
                ? ProjectionDisposition.Omitted
                : !hasFailedVisualPages || !failedVisualScope.AnalysisTruncated
                    ? ProjectionDisposition.VisualOnly
                    : ProjectionDisposition.Omitted;
            warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
                "OfficeIMO.Pdf.PowerPoint",
                "pdf-projection-analysis-truncated",
                "Document",
                disposition == ProjectionDisposition.VisualOnly
                    ? "The bounded source-content analysis stopped before every text block could be classified; the unclassified content remains in the visual page layer."
                    : "The bounded source-content analysis stopped on content that is not retained in a visual page layer.",
                disposition == ProjectionDisposition.VisualOnly
                    ? OfficeDiagnosticSeverity.Information
                    : OfficeDiagnosticSeverity.Warning,
                GetProjectionLossKind(disposition, OfficeConversionLossKind.Approximation),
                details: new Dictionary<string, string> {
                    ["Disposition"] = GetDispositionValue(disposition)
                }));
        }

        return warnings.Count == 0
            ? Array.Empty<OfficeIMO.Pdf.PdfConversionWarning>()
            : Array.AsReadOnly(warnings.ToArray());
    }

    private static void AddProjectionWarning(
        ICollection<OfficeIMO.Pdf.PdfConversionWarning> warnings,
        string code,
        string source,
        int count,
        int failedCount,
        bool hasVisualLayer,
        bool hasFailedVisualPages,
        bool pageCorrelationAvailable,
        string description,
        OfficeConversionLossKind visualOnlyLossKind = OfficeConversionLossKind.None) {
        if (count <= 0) return;
        ProjectionDisposition disposition = ResolveDisposition(
            count,
            failedCount,
            hasVisualLayer,
            hasFailedVisualPages,
            pageCorrelationAvailable);
        warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
            "OfficeIMO.Pdf.PowerPoint",
            code,
            source,
            "PDF " + description + " are not reconstructed as editable PowerPoint objects; " + GetDispositionMessage(disposition) + "." +
                (disposition == ProjectionDisposition.VisualOnly && visualOnlyLossKind != OfficeConversionLossKind.None
                    ? " The page image does not retain their interaction, metadata, alternate states, or time-dependent behavior."
                    : string.Empty),
            disposition == ProjectionDisposition.VisualOnly
                ? OfficeDiagnosticSeverity.Information
                : OfficeDiagnosticSeverity.Warning,
            GetProjectionLossKind(disposition, visualOnlyLossKind),
            details: new Dictionary<string, string> {
                ["Count"] = count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ["Disposition"] = GetDispositionValue(disposition)
            }));
    }

    private static void AddDocumentOmissionWarning(
        ICollection<OfficeIMO.Pdf.PdfConversionWarning> warnings,
        string code,
        string source,
        int count,
        string description) {
        if (count <= 0) return;
        warnings.Add(new OfficeIMO.Pdf.PdfConversionWarning(
            "OfficeIMO.Pdf.PowerPoint",
            code,
            source,
            "PDF " + description + " are not reconstructed in PowerPoint output.",
            OfficeDiagnosticSeverity.Warning,
            OfficeConversionLossKind.Omission,
            details: new Dictionary<string, string> {
                ["Count"] = count.ToString(System.Globalization.CultureInfo.InvariantCulture),
                ["Disposition"] = "Omitted"
            }));
    }

    private static ProjectionDisposition ResolveDisposition(
        int count,
        int failedCount,
        bool hasVisualLayer,
        bool hasFailedVisualPages,
        bool pageCorrelationAvailable) {
        if (!hasVisualLayer) return ProjectionDisposition.Omitted;
        if (!hasFailedVisualPages) return ProjectionDisposition.VisualOnly;
        if (!pageCorrelationAvailable) return ProjectionDisposition.Unknown;
        if (failedCount <= 0) return ProjectionDisposition.VisualOnly;
        return failedCount >= count
            ? ProjectionDisposition.Omitted
            : ProjectionDisposition.PartiallyOmitted;
    }

    private static string GetDispositionMessage(ProjectionDisposition disposition) => disposition switch {
        ProjectionDisposition.VisualOnly => "they are retained in the visual page layer",
        ProjectionDisposition.Omitted => "they are omitted because no visual page layer retains them",
        ProjectionDisposition.PartiallyOmitted => "some are retained visually and some are omitted because their source pages did not render",
        _ => "their visual retention cannot be correlated to individual source pages after a render failure"
    };

    private static string GetDispositionValue(ProjectionDisposition disposition) => disposition switch {
        ProjectionDisposition.VisualOnly => "VisualOnly",
        ProjectionDisposition.Omitted => "Omitted",
        ProjectionDisposition.PartiallyOmitted => "PartiallyOmitted",
        _ => "Unknown"
    };

    private static OfficeConversionLossKind GetProjectionLossKind(
        ProjectionDisposition disposition,
        OfficeConversionLossKind visualOnlyLossKind) => disposition switch {
            ProjectionDisposition.VisualOnly => visualOnlyLossKind,
            ProjectionDisposition.Omitted or ProjectionDisposition.PartiallyOmitted => OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };

    private enum ProjectionDisposition {
        VisualOnly,
        Omitted,
        PartiallyOmitted,
        Unknown
    }
}

/// <summary>Contains a PowerPoint presentation and the corresponding PDF conversion report.</summary>
internal sealed class PdfPowerPointConversionResult : OfficeConversionResult<PptCore.PowerPointDocument> {
    /// <summary>Gets the typed conversion report.</summary>
    public new PdfPowerPointConversionReport Report => (PdfPowerPointConversionReport)base.Report;

    internal PdfPowerPointConversionResult(PptCore.PowerPointDocument value, PdfPowerPointConversionReport report)
        : base(value, report) { }

    /// <summary>Gets whether the source contained page or document content omitted by the selected projection.</summary>
    public bool HasOmittedPageContent => Report.HasOmittedPageContent;

    /// <summary>Gets typed warnings for content that was retained only visually or omitted by the selected projection.</summary>
    public IReadOnlyList<OfficeIMO.Pdf.PdfConversionWarning> Warnings => Report.Warnings;

}
