namespace OfficeIMO.Pdf;

/// <summary>Updates for a single indirect PDF annotation during a safe full rewrite.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfAnnotationUpdateOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>Preferred mutation mode. Automatic uses a full rewrite when safe and append-only when required.</summary>
    public PdfMutationExecutionPreference ExecutionPreference { get; set; } = PdfMutationExecutionPreference.Auto;

    /// <summary>Replacement /Contents text. Null leaves the value unchanged.</summary>
    public string? Contents { get; set; }

    /// <summary>Replacement /T title text. Null leaves the value unchanged.</summary>
    public string? Title { get; set; }

    /// <summary>Replacement /NM annotation name. Null leaves the value unchanged.</summary>
    public string? Name { get; set; }

    /// <summary>Replacement /F annotation flags. Null leaves the value unchanged.</summary>
    public int? Flags { get; set; }

    /// <summary>
    /// Replacement opaque /C color, written as RGB. Null leaves the stored color unchanged, in the color space the file uses.
    /// </summary>
    public OfficeColor? Color { get; set; }

    /// <summary>
    /// Replacement opaque /IC interior color, written as RGB. Null leaves the stored color unchanged, in the color space the file uses.
    /// </summary>
    public OfficeColor? InteriorColor { get; set; }

    /// <summary>Replacement /CA annotation opacity in the 0..1 range. Null leaves the value unchanged.</summary>
    public double? Opacity { get; set; }

    /// <summary>Replacement /BS border width. Null leaves the value unchanged.</summary>
    public double? BorderWidth { get; set; }

    /// <summary>Replacement /BS border style. Null leaves the value unchanged.</summary>
    public PdfBorderStyle? BorderStyle { get; set; }

    /// <summary>Replacement /BS dash pattern. Null leaves the value unchanged.</summary>
    public IReadOnlyList<double>? BorderDashPattern { get; set; }

    /// <summary>Remove /A and /AA action dictionaries from the annotation.</summary>
    public bool RemoveActions { get; set; }

    /// <summary>Replacement annotation rectangle as left, bottom, right, top coordinates.</summary>
    public IReadOnlyList<double>? Rectangle { get; set; }

    internal IReadOnlyList<double>? RectangleDifferences { get; set; }

    /// <summary>Replacement text-markup quadrilaterals as groups of eight coordinates.</summary>
    public IReadOnlyList<double>? QuadPoints { get; set; }

    /// <summary>Replacement polygon or polyline vertices as x/y coordinate pairs.</summary>
    public IReadOnlyList<double>? Vertices { get; set; }

    /// <summary>Replacement line endpoints as x1, y1, x2, y2.</summary>
    public IReadOnlyList<double>? Line { get; set; }

    internal double? LineLeaderLength { get; set; }

    internal double? LineLeaderExtension { get; set; }

    internal IReadOnlyList<double>? LineCaptionOffset { get; set; }

    /// <summary>Replacement ink paths; every path is an x/y coordinate sequence.</summary>
    public IReadOnlyList<IReadOnlyList<double>>? InkPaths { get; set; }

    /// <summary>Replacement line-start ending name, for example None, OpenArrow, or ClosedArrow.</summary>
    public string? LineStartEnding { get; set; }

    /// <summary>Replacement line-end ending name.</summary>
    public string? LineEndEnding { get; set; }

    /// <summary>Replacement indirect annotation object used as /IRT reply parent.</summary>
    public int? InReplyToObjectNumber { get; set; }

    /// <summary>Replacement reply type stored in /RT, normally R or Group.</summary>
    public string? ReplyType { get; set; }

    /// <summary>Replacement standard annotation state and matching state model.</summary>
    public PdfAnnotationReviewState? ReviewState { get; set; }

    /// <summary>Replacement /Subj subject text. Null leaves the value unchanged.</summary>
    public string? Subject { get; set; }

    /// <summary>Replacement /IT intent name. Null leaves the value unchanged.</summary>
    public string? Intent { get; set; }

    /// <summary>Replacement popup open state for a popup annotation or linked /Popup dictionary.</summary>
    public bool? PopupOpen { get; set; }

    /// <summary>Replacement linked popup rectangle as left, bottom, right, top coordinates.</summary>
    public IReadOnlyList<double>? PopupRectangle { get; set; }

    /// <summary>Regenerates a supported normal appearance stream after applying the update.</summary>
    public bool RegenerateAppearance { get; set; }

    internal bool PreserveAppearance { get; set; }

    /// <summary>
    /// Allows append-only updates even though prior revisions retain replaced annotation data.
    /// Disabled by default because append-only output is not a sanitization boundary.
    /// </summary>
    public bool AllowResidualDataInAppendOnly { get; set; }
}
