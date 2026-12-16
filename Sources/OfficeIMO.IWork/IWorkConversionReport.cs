namespace OfficeIMO.IWork;

/// <summary>Loss-aware summary of one iWork-to-OfficeIMO projection.</summary>
public sealed class IWorkConversionReport : OfficeConversionReport {
    internal IWorkConversionReport(IWorkDocumentKind sourceKind, IWorkProjectionKind projectionKind,
        IReadOnlyList<string> buildVersions, IReadOnlyList<IWorkArchiveRecord> preservedRecords,
        IReadOnlyList<IWorkDiagnostic> diagnostics, IWorkPreviewAsset? visualPreview,
        int totalRecordCount, int preservedRecordCount, int reconstructedItemCount,
        IReadOnlyList<IWorkSourceUnit>? sourceUnits = null,
        IReadOnlyList<IWorkFormulaCellStatus>? formulaCells = null,
        IReadOnlyList<IWorkSourceReferenceIssue>? sourceReferenceIssues = null,
        IReadOnlyList<IWorkSourceDeclarationIssue>? sourceDeclarationIssues = null,
        IReadOnlyList<IWorkSourceCellIssue>? sourceCellIssues = null,
        IReadOnlyList<IWorkCellFidelityIssue>? cellFidelityIssues = null) {
        SourceKind = sourceKind;
        ProjectionKind = projectionKind;
        BuildVersions = Array.AsReadOnly(buildVersions.ToArray());
        PreservedRecords = Array.AsReadOnly(preservedRecords.ToArray());
        NativeDiagnostics = Array.AsReadOnly(diagnostics.ToArray());
        VisualPreview = visualPreview;
        TotalRecordCount = totalRecordCount;
        PreservedRecordCount = preservedRecordCount;
        ReconstructedItemCount = reconstructedItemCount;
        SourceUnits = Array.AsReadOnly((sourceUnits ?? Array.Empty<IWorkSourceUnit>()).ToArray());
        SourceUnitCounts = Array.AsReadOnly(global::OfficeIMO.Internal.EnumCompat.GetValues<IWorkSourceUnitKind>()
            .Select(kind => new IWorkSourceUnitCount(kind, SourceUnits)).ToArray());
        FormulaCells = Array.AsReadOnly((formulaCells ?? Array.Empty<IWorkFormulaCellStatus>()).ToArray());
        FormulaSummary = new IWorkFormulaSummary(FormulaCells);
        SourceReferenceIssues = Array.AsReadOnly((sourceReferenceIssues ?? Array.Empty<IWorkSourceReferenceIssue>()).ToArray());
        SourceDeclarationIssues = Array.AsReadOnly((sourceDeclarationIssues ?? Array.Empty<IWorkSourceDeclarationIssue>()).ToArray());
        CellFidelityIssues = Array.AsReadOnly((cellFidelityIssues ?? Array.Empty<IWorkCellFidelityIssue>()).ToArray());
        SourceCellIssues = Array.AsReadOnly((sourceCellIssues ?? Array.Empty<IWorkSourceCellIssue>()).ToArray());
        var fidelityDiagnostics = new List<OfficeDiagnostic>();
        foreach (IWorkDiagnostic diagnostic in NativeDiagnostics) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                diagnostic.Code,
                diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                diagnostic.Message,
                diagnostic.EntryPath,
                "OfficeIMO.IWork",
                diagnostic.LossKind));
        }
        if (ProjectionKind == IWorkProjectionKind.VisualFallback) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                "IWORK_VISUAL_FALLBACK",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                "The source was represented by a visual preview instead of editable reconstruction.",
                null,
                "OfficeIMO.IWork",
                VisualPreview?.Coverage == IWorkVisualCoverage.FullDocument
                    ? global::OfficeIMO.OfficeConversionLossKind.Approximation
                    : global::OfficeIMO.OfficeConversionLossKind.Omission));
        }
        if (UnassessedRecordCount > 0) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                "IWORK_RECORD_FIDELITY_UNASSESSED",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                UnassessedRecordCount + " source record(s) remain available for preservation, but record-level fidelity has not been assessed. This count is not a count of omitted content.",
                null,
                "OfficeIMO.IWork",
                global::OfficeIMO.OfficeConversionLossKind.Unassessed));
        }
        if (SourceReferenceIssues.Count > 0) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                "IWORK_SOURCE_REFERENCES_UNRESOLVED",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                SourceReferenceIssues.Count + " declared reference occurrence(s) in assessed content paths could not be resolved. These occurrences do not identify omitted objects or establish visual coverage.",
                null,
                "OfficeIMO.IWork",
                global::OfficeIMO.OfficeConversionLossKind.Unassessed));
        }
        if (SourceDeclarationIssues.Count > 0) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                "IWORK_SOURCE_DECLARATIONS_UNASSESSED",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                SourceDeclarationIssues.Count + " selected source path(s) contain unreadable, rejected or unsupported declarations. Their nested references and content coverage remain unknown; these are not omitted-object counts.",
                null,
                "OfficeIMO.IWork",
                global::OfficeIMO.OfficeConversionLossKind.Unassessed));
        }
        if (SourceCellIssues.Count > 0) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                "IWORK_SOURCE_CELLS_UNDECODED",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                SourceCellIssues.Count + " materialized selected cell(s) could not be decoded. Their source contents remain unassessed; this is not a count of omitted cells or unreadable storage entries.",
                null,
                "OfficeIMO.IWork",
                global::OfficeIMO.OfficeConversionLossKind.Unassessed));
        }
        if (FormulaSummary.UnassessedExpressionCount > 0) {
            fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
                "IWORK_FORMULA_CELLS_UNASSESSED",
                global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
                "Supported cell headers declare formulas whose contents could not be decoded; their expressions and caches remain unassessed.",
                null,
                "OfficeIMO.IWork",
                global::OfficeIMO.OfficeConversionLossKind.Unassessed));
        }
        FidelityDiagnostics = fidelityDiagnostics.AsReadOnly();
    }

    /// <summary>Gets the source iWork application.</summary>
    public IWorkDocumentKind SourceKind { get; }
    /// <summary>Gets whether the result contains editable reconstruction or a visual preview fallback.</summary>
    public IWorkProjectionKind ProjectionKind { get; }
    /// <summary>Gets producer build-history strings stored by the package.</summary>
    public IReadOnlyList<string> BuildVersions { get; }
    /// <summary>Gets source IWA payloads retained for inspection, including consumed, partially consumed, and auxiliary records. Presence here does not imply content was omitted.</summary>
    public IReadOnlyList<IWorkArchiveRecord> PreservedRecords { get; }
    /// <summary>Gets parser and projection diagnostics.</summary>
    public IReadOnlyList<IWorkDiagnostic> NativeDiagnostics { get; }
    /// <summary>Gets category-preserving diagnostics for downstream acceptance policies.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics { get; }
    /// <summary>Gets the preview used by visual fallback, when applicable.</summary>
    public IWorkPreviewAsset? VisualPreview { get; }
    /// <summary>Gets the total number of IWA payload records in the source.</summary>
    public int TotalRecordCount { get; }
    /// <summary>Gets the number of source IWA payloads covered by preservation accounting, even when report payload details were excluded by the read options.</summary>
    public int PreservedRecordCount { get; }
    /// <summary>Gets the source record count without a field-level fidelity assessment. Auxiliary and consumed records are included; this is not an omission count.</summary>
    public int UnassessedRecordCount => TotalRecordCount;
    /// <summary>Gets the number of semantic paragraphs, cells, slides, or other items reconstructed by the adapter.</summary>
    public int ReconstructedItemCount { get; }
    /// <summary>Gets identified primary document, sheet, slide, table-info, text-storage, image, and explicitly omitted unsupported records selected by the semantic projection, with known destination outcomes. Inactive records and unresolved references are excluded; this is not a complete content inventory.</summary>
    public IReadOnlyList<IWorkSourceUnit> SourceUnits { get; }
    /// <summary>Gets per-kind counts of identified selected source units. Reconstructed units can still contain omitted, approximated, or unassessed fields; visual fallback does not establish individual unit coverage.</summary>
    public IReadOnlyList<IWorkSourceUnitCount> SourceUnitCounts { get; }
    /// <summary>Gets unresolved declared reference occurrences in assessed document, drawable, table and text-formatting fields. This is not a complete dependency inventory or a count of omitted objects. Repeated occurrences remain separate, and visual fallback does not resolve them.</summary>
    public IReadOnlyList<IWorkSourceReferenceIssue> SourceReferenceIssues { get; }
    /// <summary>Gets unreadable or rejected declarations at selected source paths, separately from resolved object identities and failed references. Repeated selection of a shared path reports it once. Visual fallback does not establish coverage.</summary>
    public IReadOnlyList<IWorkSourceDeclarationIssue> SourceDeclarationIssues { get; }
    /// <summary>Gets decoding failures for materialized selected cells, including visual fallback. Native error markers, inactive tables and unmaterialized storage are excluded. The inventory is bounded by the source-wide materialized-cell limit and does not establish destination cell outcomes.</summary>
    public IReadOnlyList<IWorkSourceCellIssue> SourceCellIssues { get; }
    /// <summary>Gets identified source cells with unsupported selectors, unresolved style fields, omitted comments or approximate numeric values.
    /// Absence does not establish complete fidelity.</summary>
    public IReadOnlyList<IWorkCellFidelityIssue> CellFidelityIssues { get; }
    /// <summary>Gets source expression and cache assessments for declared formula cells, including supported headers in undecoded cells and visual fallback. These do not establish destination formula preservation or cache freshness.</summary>
    public IReadOnlyList<IWorkFormulaCellStatus> FormulaCells { get; }
    /// <summary>Gets aggregate source expression/cache assessment, including unassessed declared formulas. Unknown headers and inactive table records are excluded.</summary>
    public IWorkFormulaSummary FormulaSummary { get; }
    /// <summary>Gets the original sheet and table identity and the written name of every generated worksheet. Empty unless a Numbers source was converted to Excel.</summary>
    public IReadOnlyList<NumbersWorksheetMapping> WorksheetMappings { get; private set; } = Array.Empty<NumbersWorksheetMapping>();

    internal IWorkConversionReport WithWorksheetMappings(IEnumerable<NumbersWorksheetMapping> mappings) {
        WorksheetMappings = Array.AsReadOnly(mappings.ToArray());
        return this;
    }
    /// <summary>Gets whether any typed fidelity diagnostic reports omission, approximation, failure, or unassessed fidelity.</summary>
    public override bool HasLoss => FidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != global::OfficeIMO.OfficeConversionLossKind.None);
    /// <summary>Gets whether the parser or semantic projection reported an error diagnostic.</summary>
    public bool HasErrors => NativeDiagnostics.Any(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error);
    /// <summary>Gets whether editable output needed the partial-reconstruction policy, including known source or destination omissions.</summary>
    public bool IsPartialEditableReconstruction => ProjectionKind == IWorkProjectionKind.EditableReconstruction
        && NativeDiagnostics.Any(diagnostic => diagnostic.Code == "IWORK_PARTIAL_EDITABLE_RECONSTRUCTION"
            || diagnostic.LossKind == global::OfficeIMO.OfficeConversionLossKind.Omission);

    /// <summary>Throws unless the output is an editable reconstruction without explicitly partial content.</summary>
    public IWorkConversionReport RequireCompleteEditableReconstruction() {
        RequireEditableReconstruction();
        if (IsPartialEditableReconstruction) {
            throw new InvalidOperationException("The iWork source contains explicitly partial editable reconstruction.");
        }
        return this;
    }

    /// <summary>Throws unless a visual fallback is known to cover the complete source.</summary>
    public IWorkConversionReport RequireCompleteVisualCoverage() {
        if (ProjectionKind != IWorkProjectionKind.VisualFallback || !HasCompleteVisualCoverage) {
            throw new InvalidOperationException("The output is not a visual fallback with known complete document coverage.");
        }
        return this;
    }

    /// <summary>Gets whether the visual fallback is known to cover the complete source rather than a first-page or composite preview.</summary>
    public bool HasCompleteVisualCoverage => VisualPreview?.Coverage == IWorkVisualCoverage.FullDocument;

    /// <summary>Throws when the result is a visual fallback rather than editable reconstruction.</summary>
    public IWorkConversionReport RequireEditableReconstruction() {
        if (ProjectionKind != IWorkProjectionKind.EditableReconstruction) {
            throw new InvalidOperationException("The iWork source was projected as a visual fallback, not editable content.");
        }
        return this;
    }

    /// <summary>Throws when the projection reported errors.</summary>
    public IWorkConversionReport RequireNoErrors() {
        if (HasErrors) {
            throw new InvalidOperationException("The iWork conversion reported errors: "
                + string.Join("; ", NativeDiagnostics.Where(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error).Take(8)));
        }
        return this;
    }

    /// <summary>Throws when any typed fidelity diagnostic reports omission, approximation, failure, or unassessed fidelity.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("The iWork conversion contains a typed fidelity diagnostic reporting omission, approximation, failure, or unassessed fidelity.", this);
}
