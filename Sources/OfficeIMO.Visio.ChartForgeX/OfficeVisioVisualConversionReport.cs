using global::ChartForgeX.VisualArtifacts;

using OfficeIMO.ChartForgeX;

namespace OfficeIMO.Visio.ChartForgeX;

/// <summary>Describes semantic fidelity decisions made during native Visio projection.</summary>
public sealed class OfficeVisioVisualConversionReport : OfficeConversionReport {
    private readonly List<OfficeDiagnostic> _diagnostics = new List<OfficeDiagnostic>();
    private readonly IReadOnlyList<OfficeDiagnostic> _readOnlyDiagnostics;

    internal OfficeVisioVisualConversionReport() {
        _readOnlyDiagnostics = _diagnostics.AsReadOnly();
    }

    /// <summary>Gets the broad CFX artifact or authoring kind that was projected.</summary>
    public VisualArtifactKind ArtifactKind { get; internal set; }

    /// <summary>Gets the structured semantic family that selected the native projection.</summary>
    public VisualArtifactInterchangeFamily SemanticFamily { get; internal set; }

    /// <summary>Gets whether every projected object remains independently editable in Visio.</summary>
    public bool AllProjectedObjectsEditable { get; internal set; }

    /// <summary>Gets the OfficeIMO.Visio native builder used for the projection.</summary>
    public OfficeVisioVisualProjectionKind Projection { get; internal set; }

    /// <summary>Gets the number of projected groups or containers.</summary>
    public int GroupCount { get; internal set; }

    /// <summary>Gets the number of projected nodes or participants.</summary>
    public int NodeCount { get; internal set; }

    /// <summary>Gets the number of projected connectors or messages.</summary>
    public int EdgeCount { get; internal set; }

    /// <summary>Gets the number of projected notes or combined fragments.</summary>
    public int AnnotationCount { get; internal set; }

    /// <summary>
    /// Gets the projection findings. Each code is an <see cref="OfficeDiagnosticCodes"/> value, and the location names the source
    /// entity as <c>Kind:id/feature</c>, for example <c>Edge:e1/route</c>.
    /// </summary>
    protected override IReadOnlyList<OfficeDiagnostic> GetDiagnostics() => _readOnlyDiagnostics;

    /// <summary>Gets whether at least one source semantic was approximated or omitted.</summary>
    public override bool HasLoss => _diagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);

    /// <summary>Throws when native Visio projection reported possible fidelity loss.</summary>
    protected override OfficeConversionException CreateLossException() => new OfficeConversionException("ChartForgeX native Visio projection reported possible fidelity loss. Inspect Diagnostics for details.", this);

    internal void Warn(
        OfficeVisioVisualDiagnosticCode code,
        OfficeVisioVisualEntityKind entityKind,
        string? entityId,
        string? feature,
        string message) =>
        AddDiagnostic(code, OfficeDiagnosticSeverity.Warning, entityKind, entityId, feature, message);

    internal void Info(
        OfficeVisioVisualDiagnosticCode code,
        OfficeVisioVisualEntityKind entityKind,
        string? entityId,
        string? feature,
        string message) =>
        AddDiagnostic(code, OfficeDiagnosticSeverity.Information, entityKind, entityId, feature, message);

    private void AddDiagnostic(
        OfficeVisioVisualDiagnosticCode code,
        OfficeDiagnosticSeverity severity,
        OfficeVisioVisualEntityKind entityKind,
        string? entityId,
        string? feature,
        string message) {
        _diagnostics.Add(new OfficeDiagnostic(
            ResolveCode(code),
            severity,
            message,
            ResolveLocation(entityKind, entityId, feature),
            "OfficeIMO.ChartForgeX.Visio",
            ResolveLossKind(code, severity)));
    }

    private static string ResolveCode(OfficeVisioVisualDiagnosticCode code) => code switch {
        OfficeVisioVisualDiagnosticCode.WatermarkNotProjected => OfficeDiagnosticCodes.WatermarkNotProjected,
        OfficeVisioVisualDiagnosticCode.LayoutRecomputed => OfficeDiagnosticCodes.LayoutRecomputed,
        OfficeVisioVisualDiagnosticCode.LayoutNormalized => OfficeDiagnosticCodes.LayoutNormalized,
        OfficeVisioVisualDiagnosticCode.DirectionNormalized => OfficeDiagnosticCodes.DirectionNormalized,
        OfficeVisioVisualDiagnosticCode.LineStyleNormalized => OfficeDiagnosticCodes.LineStyleNormalized,
        OfficeVisioVisualDiagnosticCode.ColorNotProjected => OfficeDiagnosticCodes.ColorNotProjected,
        OfficeVisioVisualDiagnosticCode.TooltipRetainedAsShapeData => OfficeDiagnosticCodes.TooltipRetainedAsShapeData,
        OfficeVisioVisualDiagnosticCode.TooltipNotProjected => OfficeDiagnosticCodes.TooltipNotProjected,
        OfficeVisioVisualDiagnosticCode.ExtensionKeyRenamed => OfficeDiagnosticCodes.ExtensionKeyRenamed,
        OfficeVisioVisualDiagnosticCode.MetricNameRenamed => OfficeDiagnosticCodes.MetricNameRenamed,
        OfficeVisioVisualDiagnosticCode.DetailFieldRenamed => OfficeDiagnosticCodes.DetailFieldRenamed,
        OfficeVisioVisualDiagnosticCode.IdRemapped => OfficeDiagnosticCodes.IdRemapped,
        OfficeVisioVisualDiagnosticCode.GroupNotProjected => OfficeDiagnosticCodes.GroupNotProjected,
        OfficeVisioVisualDiagnosticCode.AnnotationNotProjected => OfficeDiagnosticCodes.AnnotationNotProjected,
        OfficeVisioVisualDiagnosticCode.ExtensionsNotProjected => OfficeDiagnosticCodes.ExtensionsNotProjected,
        OfficeVisioVisualDiagnosticCode.AccessibilityNotProjected => OfficeDiagnosticCodes.AccessibilityNotProjected,
        OfficeVisioVisualDiagnosticCode.PresentationNotProjected => OfficeDiagnosticCodes.PresentationNotProjected,
        OfficeVisioVisualDiagnosticCode.ScenarioNotProjected => OfficeDiagnosticCodes.ScenarioNotProjected,
        OfficeVisioVisualDiagnosticCode.ArtworkNotProjected => OfficeDiagnosticCodes.ArtworkNotProjected,
        OfficeVisioVisualDiagnosticCode.EdgePresentationNormalized => OfficeDiagnosticCodes.EdgePresentationNormalized,
        OfficeVisioVisualDiagnosticCode.PortAttachmentNormalized => OfficeDiagnosticCodes.PortAttachmentNormalized,
        OfficeVisioVisualDiagnosticCode.EndpointLabelsNotRendered => OfficeDiagnosticCodes.EndpointLabelsNotRendered,
        OfficeVisioVisualDiagnosticCode.NoteNormalized => OfficeDiagnosticCodes.NoteNormalized,
        OfficeVisioVisualDiagnosticCode.ShapeDataDisabled => OfficeDiagnosticCodes.ShapeDataDisabled,
        OfficeVisioVisualDiagnosticCode.HyperlinkNotProjected => OfficeDiagnosticCodes.HyperlinkNotProjected,
        OfficeVisioVisualDiagnosticCode.SemanticLoss => OfficeDiagnosticCodes.SemanticLoss,
        OfficeVisioVisualDiagnosticCode.DetailsNotRendered => OfficeDiagnosticCodes.DetailsNotRendered,
        OfficeVisioVisualDiagnosticCode.NodeKindNormalized => OfficeDiagnosticCodes.NodeKindNormalized,
        OfficeVisioVisualDiagnosticCode.TitleNotProjected => OfficeDiagnosticCodes.TitleNotProjected,
        OfficeVisioVisualDiagnosticCode.GeometryOutsidePage => OfficeDiagnosticCodes.GeometryOutsidePage,
        OfficeVisioVisualDiagnosticCode.ActivationNotProjected => OfficeDiagnosticCodes.ActivationNotProjected,
        OfficeVisioVisualDiagnosticCode.BranchDividerNotProjected => OfficeDiagnosticCodes.BranchDividerNotProjected,
        OfficeVisioVisualDiagnosticCode.NodeShapeNormalized => OfficeDiagnosticCodes.NodeShapeNormalized,
        _ => throw new ArgumentOutOfRangeException(nameof(code), code, null)
    };

    private static OfficeConversionLossKind ResolveLossKind(
        OfficeVisioVisualDiagnosticCode code,
        OfficeDiagnosticSeverity severity) {
        if (severity == OfficeDiagnosticSeverity.Information) return OfficeConversionLossKind.None;
        return code switch {
            OfficeVisioVisualDiagnosticCode.WatermarkNotProjected or
            OfficeVisioVisualDiagnosticCode.ColorNotProjected or
            OfficeVisioVisualDiagnosticCode.TooltipNotProjected or
            OfficeVisioVisualDiagnosticCode.GroupNotProjected or
            OfficeVisioVisualDiagnosticCode.AnnotationNotProjected or
            OfficeVisioVisualDiagnosticCode.ExtensionsNotProjected or
            OfficeVisioVisualDiagnosticCode.AccessibilityNotProjected or
            OfficeVisioVisualDiagnosticCode.PresentationNotProjected or
            OfficeVisioVisualDiagnosticCode.ScenarioNotProjected or
            OfficeVisioVisualDiagnosticCode.ArtworkNotProjected or
            OfficeVisioVisualDiagnosticCode.EndpointLabelsNotRendered or
            OfficeVisioVisualDiagnosticCode.ShapeDataDisabled or
            OfficeVisioVisualDiagnosticCode.HyperlinkNotProjected or
            OfficeVisioVisualDiagnosticCode.ActivationNotProjected or
            OfficeVisioVisualDiagnosticCode.BranchDividerNotProjected or
            OfficeVisioVisualDiagnosticCode.DetailsNotRendered or
            OfficeVisioVisualDiagnosticCode.TitleNotProjected => OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };
    }

    private static string ResolveLocation(
        OfficeVisioVisualEntityKind entityKind,
        string? entityId,
        string? feature) {
        string location = entityKind.ToString();
        if (!string.IsNullOrEmpty(entityId)) location += ":" + entityId;
        if (!string.IsNullOrEmpty(feature)) location += "/" + feature;
        return location;
    }

}
