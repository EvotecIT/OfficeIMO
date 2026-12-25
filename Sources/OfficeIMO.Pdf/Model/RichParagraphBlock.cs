using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed class RichParagraphBlock : IPdfBlock {
    public System.Collections.Generic.IReadOnlyList<PdfTextRun> Runs { get; }
    public OfficeAlignment Alignment { get; }
    /// <summary>Start or End when alignment follows the resolved paragraph direction; <see cref="Alignment"/> is its left-to-right form.</summary>
    internal OfficeAlignment? LogicalAlign { get; }
    public global::OfficeIMO.OfficeColor? DefaultColor { get; }
    public PdfParagraphStyle? Style { get; }
    /// <summary>The live authoring paragraph whose runs this block renders, when it came from one.</summary>
    internal PdfParagraph? Source { get; }
    /// <summary>Tagged structure type of the paragraph's text; generated contents entries use Reference.</summary>
    internal string StructureType { get; private set; } = "P";
    private int? _explicitBidiLevel;
    /// <summary>Whether the paragraph belongs to right-to-left content, where tab stops also count from the right edge.</summary>
    internal bool InheritsRightToLeft { get; private set; }

    internal int? ExplicitBidiLevel => Source == null ? _explicitBidiLevel ?? InheritedBidiLevel : Source.BaseDirection switch {
        OfficeTextDirection.LeftToRight => 0,
        OfficeTextDirection.RightToLeft => 1,
        _ => InheritedBidiLevel
    };

    // Text without right-to-left letters, such as numbers and Latin names, keeps its own order in right-to-left content.
    private int? InheritedBidiLevel => InheritsRightToLeft && Runs.Any(run => OfficeUnicodeBidi.ContainsRightToLeft(run.Text)) ? 1 : null;

    /// <summary>Lays the paragraph out as part of right-to-left content unless it has a direction of its own.</summary>
    internal RichParagraphBlock InheritRightToLeft(bool value = true) {
        InheritsRightToLeft = value;
        return this;
    }

    /// <summary>Orders all text from right to left, also when it holds digits and punctuation only.</summary>
    internal RichParagraphBlock ForceRightToLeft() {
        _explicitBidiLevel = 1;
        return this;
    }

    // Direction of the whole paragraph from its first strong character, cached for the run count it was resolved
    // from: a live paragraph can still gain runs after it was rendered or assessed.
    private bool _rightToLeft;
    private int _rightToLeftRunCount = -1;

    internal bool ResolveRightToLeft(System.Func<System.Collections.Generic.IReadOnlyList<PdfTextRun>, bool> resolve) {
        if (ExplicitBidiLevel is int level) return level == 1;
        if (InheritsRightToLeft) return true;
        int runCount = Runs.Count;
        if (_rightToLeftRunCount != runCount) {
            _rightToLeft = resolve(Runs);
            _rightToLeftRunCount = runCount;
        }
        return _rightToLeft;
    }

    public RichParagraphBlock(System.Collections.Generic.IEnumerable<PdfTextRun> runs, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? defaultColor, PdfParagraphStyle? style = null)
        : this(runs, alignment, defaultColor, style, logicalAlign: null) {
    }

    /// <summary>Copies runs with the source paragraph's alignment, direction and optional inherited color.</summary>
    internal RichParagraphBlock(System.Collections.Generic.IEnumerable<PdfTextRun> runs, RichParagraphBlock source,
        PdfParagraphStyle? style, global::OfficeIMO.OfficeColor? inheritedColor = null)
        : this(runs, source.Alignment, source.DefaultColor ?? inheritedColor, style, source.LogicalAlign) {
        _explicitBidiLevel = source.ExplicitBidiLevel;
        InheritsRightToLeft = source.InheritsRightToLeft;
    }

    private RichParagraphBlock(System.Collections.Generic.IEnumerable<PdfTextRun> runs, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? defaultColor, PdfParagraphStyle? style, OfficeAlignment? logicalAlign) {
        Guard.NotNull(runs, nameof(runs));
        alignment = Guard.ParagraphAlign(alignment, nameof(alignment), "Paragraph");
        var snapshot = new System.Collections.Generic.List<PdfTextRun>();
        snapshot.AddRange(runs);
        Alignment = alignment; LogicalAlign = logicalAlign; DefaultColor = defaultColor; Style = style?.Clone(); Runs = snapshot.AsReadOnly();
    }

    // Canvas items already own a captured run list; reuse it while painting prepared lines.
    internal RichParagraphBlock(PdfCanvasTextItem item) {
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs = item.Runs;
        Guard.NotNull(runs, nameof(runs));
        OfficeAlignment alignment = item.Alignment;
        Alignment = Guard.ParagraphAlign(alignment, nameof(alignment), "Paragraph");
        DefaultColor = item.DefaultColor; Runs = runs;
    }

    // Shares runs the caller already holds as an immutable snapshot (a table cell's) rather than copying them on
    // every paint of the cell.
    internal static RichParagraphBlock ForSnapshot(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? defaultColor) =>
        new RichParagraphBlock(runs, Guard.ParagraphAlign(alignment, nameof(alignment), "Paragraph"), defaultColor, shared: true);

    private RichParagraphBlock(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, OfficeAlignment alignment, global::OfficeIMO.OfficeColor? defaultColor, bool shared) {
        Alignment = alignment; DefaultColor = defaultColor; Runs = runs;
    }

    // Shares the paragraph's run list so later AddText/Set* calls on the returned paragraph are rendered.
    internal RichParagraphBlock(PdfParagraph paragraph, PdfParagraphStyle? style) {
        Source = paragraph;
        Alignment = paragraph.Alignment; LogicalAlign = paragraph.LogicalAlignment; DefaultColor = paragraph.FallbackColor; Style = style?.Clone(); Runs = paragraph.Runs;
    }

    private RichParagraphBlock(RichParagraphBlock source, PdfParagraphStyle? style) {
        Source = source.Source;
        _explicitBidiLevel = source._explicitBidiLevel;
        InheritsRightToLeft = source.InheritsRightToLeft;
        Alignment = source.Alignment; LogicalAlign = source.LogicalAlign; DefaultColor = source.DefaultColor; Style = style; Runs = source.Runs;
        StructureType = source.StructureType;
    }

    internal RichParagraphBlock AsStructure(string structureType) {
        StructureType = structureType;
        return this;
    }

    /// <summary>Same runs (still live when authored through a paragraph) with another layout style.</summary>
    internal RichParagraphBlock WithStyle(PdfParagraphStyle? style) => new RichParagraphBlock(this, style?.Clone());
}
