namespace OfficeIMO.Markdown;

/// <summary>
/// Lightweight diagnostic emitted for each document transform application.
/// </summary>
public sealed class MarkdownDocumentTransformDiagnostic {
    /// <summary>
    /// Known source stage that invoked the transform pipeline.
    /// </summary>
    public MarkdownDocumentTransformSource Source { get; init; }

    /// <summary>
    /// Transform type name.
    /// </summary>
    public string TransformName { get; init; } = string.Empty;

    /// <summary>
    /// Number of top-level blocks before the transform ran.
    /// </summary>
    public int BlockCountBefore { get; init; }

    /// <summary>
    /// Number of top-level blocks after the transform ran.
    /// </summary>
    public int BlockCountAfter { get; init; }

    /// <summary>
    /// Whether the transform returned a different document instance.
    /// </summary>
    public bool ReplacedDocument { get; init; }

    /// <summary>
    /// First top-level block index affected before the transform ran.
    /// </summary>
    public int ChangedBlockStartBefore { get; init; }

    /// <summary>
    /// Number of contiguous top-level blocks affected before the transform ran.
    /// </summary>
    public int ChangedBlockCountBefore { get; init; }

    /// <summary>
    /// First top-level block index affected after the transform ran.
    /// </summary>
    public int ChangedBlockStartAfter { get; init; }

    /// <summary>
    /// Number of contiguous top-level blocks affected after the transform ran.
    /// </summary>
    public int ChangedBlockCountAfter { get; init; }

    /// <summary>
    /// Indicates whether the transform changed any top-level block fingerprints.
    /// </summary>
    public bool HasChangedBlocks => ChangedBlockCountBefore > 0 || ChangedBlockCountAfter > 0;

    /// <summary>
    /// Aggregate source span of the affected input blocks when original syntax spans are available.
    /// </summary>
    public MarkdownSourceSpan? AffectedSourceSpan { get; init; }

    /// <summary>
    /// Source spans of individual top-level input blocks affected by the transform, when available.
    /// </summary>
    public IReadOnlyList<MarkdownSourceSpan> AffectedSourceSpans { get; init; } = Array.Empty<MarkdownSourceSpan>();

    /// <summary>
    /// Deepest original block-like syntax path overlapping the affected source span when available.
    /// </summary>
    public string? AffectedOriginalBlockPath { get; internal set; }

    /// <summary>
    /// Deepest original syntax path overlapping the affected source span when available.
    /// </summary>
    public string? AffectedOriginalNodePath { get; internal set; }

    /// <summary>
    /// Source span of the original block-like syntax node identified by <see cref="AffectedOriginalBlockPath"/>.
    /// </summary>
    public MarkdownSourceSpan? AffectedOriginalBlockSpan { get; internal set; }

    /// <summary>
    /// Source span of the original syntax node identified by <see cref="AffectedOriginalNodePath"/>.
    /// </summary>
    public MarkdownSourceSpan? AffectedOriginalNodeSpan { get; internal set; }

    /// <summary>
    /// Deepest final block-like syntax path overlapping the affected source span when available.
    /// </summary>
    public string? AffectedFinalBlockPath { get; internal set; }

    /// <summary>
    /// Deepest final syntax path overlapping the affected source span when available.
    /// </summary>
    public string? AffectedFinalNodePath { get; internal set; }

    /// <summary>
    /// Source span of the final block-like syntax node identified by <see cref="AffectedFinalBlockPath"/>.
    /// </summary>
    public MarkdownSourceSpan? AffectedFinalBlockSpan { get; internal set; }

    /// <summary>
    /// Source span of the final syntax node identified by <see cref="AffectedFinalNodePath"/>.
    /// </summary>
    public MarkdownSourceSpan? AffectedFinalNodeSpan { get; internal set; }
}
