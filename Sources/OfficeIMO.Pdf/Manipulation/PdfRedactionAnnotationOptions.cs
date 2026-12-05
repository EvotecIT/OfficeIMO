namespace OfficeIMO.Pdf;

/// <summary>Options for a standard PDF /Redact review annotation.</summary>
/// <remarks>Native page coordinates use default user-space units: one unit is /UserUnit physical points (1/72 inch each), defaulting to 1. Local text/font and matrix values retain their native coordinate spaces. Explicit visual projections use their documented coordinates.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class PdfRedactionAnnotationOptions : IPdfOperationCancellation {
    /// <summary>Creates options for a required review region.</summary>
    public PdfRedactionAnnotationOptions(PdfRedactionRegion region) {
        Region = region ?? throw new ArgumentNullException(nameof(region));
    }

    /// <summary>Region recorded by the annotation.</summary>
    public PdfRedactionRegion Region { get; }
    /// <summary>Optional review note stored in /Contents.</summary>
    public string? Contents { get; set; }
    /// <summary>Optional author stored in /T.</summary>
    public string? Author { get; set; }
    /// <summary>Optional stable annotation name stored in /NM.</summary>
    public string? Name { get; set; }
    /// <summary>Annotation color. Defaults to red.</summary>
    public IReadOnlyList<double> Color { get; set; } = new[] { 1D, 0D, 0D };
    /// <summary>Maximum canonical areas authored from the region, from 1 through 64. Defaults to 16 while annotation creation performs one bounded rewrite per area.</summary>
    public int MaximumAnnotations { get; set; } = 16;
    // Operation cancellation; public methods take it as a parameter and bind it to a per-call copy.
    System.Threading.CancellationToken IPdfOperationCancellation.CancellationToken { get => CancellationToken; set => CancellationToken = value; }

    internal System.Threading.CancellationToken CancellationToken { get; set; }

    object IPdfOperationCancellation.CloneForOperation() => MemberwiseClone();
}
