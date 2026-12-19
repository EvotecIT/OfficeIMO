namespace OfficeIMO.Pdf;

/// <summary>Creates a standard annotation on an existing PDF page.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfAnnotationCreateOptions : IPdfOperationCancellation {
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();

    /// <summary>One-based target page number.</summary>
    public int PageNumber { get; set; } = 1;
    /// <summary>PDF annotation subtype such as Text, FreeText, Highlight, Line, Square, Circle, Polygon, PolyLine, Ink, Stamp, or Caret.</summary>
    public string Subtype { get; set; } = "Text";
    /// <summary>Annotation rectangle as left, bottom, right, top.</summary>
    public IReadOnlyList<double> Rectangle { get; set; } = new[] { 36D, 36D, 54D, 54D };
    /// <summary>Optional annotation contents.</summary>
    public string? Contents { get; set; }
    /// <summary>URI action target for a Link annotation. Other annotation subtypes must leave this null.</summary>
    public string? LinkUri { get; set; }
    /// <summary>One-based page in this document that a Link annotation opens, fitted to the window. Use instead of <see cref="LinkUri"/>.</summary>
    public int? LinkPageNumber { get; set; }
    /// <summary>Optional author/title.</summary>
    public string? Title { get; set; }
    /// <summary>Optional stable /NM name.</summary>
    public string? Name { get; set; }
    /// <summary>Annotation flags. The default enables printing.</summary>
    public int Flags { get; set; } = 4;
    /// <summary>Optional annotation color. It must be opaque; use <see cref="Opacity"/> for transparency.</summary>
    public OfficeColor? Color { get; set; }
    /// <summary>Optional interior (fill) color. It must be opaque; use <see cref="Opacity"/> for transparency.</summary>
    public OfficeColor? InteriorColor { get; set; }
    /// <summary>Optional annotation opacity from 0 through 1.</summary>
    public double? Opacity { get; set; }
    /// <summary>Optional border width.</summary>
    public double? BorderWidth { get; set; }
    /// <summary>Optional standard border style.</summary>
    public PdfBorderStyle? BorderStyle { get; set; }
    /// <summary>Optional border dash pattern.</summary>
    public IReadOnlyList<double>? BorderDashPattern { get; set; }
    /// <summary>Optional text-markup quadrilaterals.</summary>
    public IReadOnlyList<double>? QuadPoints { get; set; }
    /// <summary>Optional polygon/polyline vertices.</summary>
    public IReadOnlyList<double>? Vertices { get; set; }
    /// <summary>Optional line endpoints.</summary>
    public IReadOnlyList<double>? Line { get; set; }
    /// <summary>Optional ink paths.</summary>
    public IReadOnlyList<IReadOnlyList<double>>? InkPaths { get; set; }
    /// <summary>Optional line-start ending name.</summary>
    public string? LineStartEnding { get; set; }
    /// <summary>Optional line-end ending name.</summary>
    public string? LineEndEnding { get; set; }
    /// <summary>Optional icon or stamp name stored in /Name.</summary>
    public string? IconName { get; set; }
    /// <summary>Optional reply-parent annotation object number.</summary>
    public int? InReplyToObjectNumber { get; set; }
    /// <summary>Reply type, normally R or Group.</summary>
    public string? ReplyType { get; set; }
    /// <summary>Optional standard annotation review state.</summary>
    public PdfAnnotationReviewState? ReviewState { get; set; }
    /// <summary>Optional annotation subject stored in /Subj.</summary>
    public string? Subject { get; set; }
    /// <summary>Optional annotation intent name stored in /IT.</summary>
    public string? Intent { get; set; }
    /// <summary>Creates and links a popup annotation.</summary>
    public bool CreatePopup { get; set; }
    /// <summary>Popup rectangle. Defaults beside the parent rectangle.</summary>
    public IReadOnlyList<double>? PopupRectangle { get; set; }
    /// <summary>Initial popup open state.</summary>
    public bool PopupOpen { get; set; }
    /// <summary>Generates a normal appearance for supported visual subtypes.</summary>
    public bool GenerateAppearance { get; set; } = true;
    /// <summary>Preferred full-rewrite or append-only mutation mode.</summary>
    public PdfMutationExecutionPreference ExecutionPreference { get; set; } = PdfMutationExecutionPreference.Auto;
}
