using System.Collections.ObjectModel;

namespace OfficeIMO.Drawing;

/// <summary>A paragraph whose styled runs and layout are resolved with the drawing's render-time fonts.</summary>
public sealed class OfficeRichTextParagraph {
    // A native flow slice ending at a soft region boundary still justifies its last line.
    internal bool ContinuesInNextRegion { get; set; }
    // Native Publisher PDF reference metrics are opt-in; ordinary drawing keeps its defaults.
    internal bool UsesPublisherFontMetrics { get; set; }
    // Slide text advances by exact fractions of a point; ordinary drawing rounds relative advances up to whole points.
    internal bool KeepsFractionalAdvances { get; set; }
    // Native source layout uses the first setting in each qualified font/line context.
    internal bool UsesPublisherKerningContext { get; set; }
    // A style change inside a word is not a place to wrap, unless the run before it ends with a hyphen.
    internal bool KeepsStyledWords { get; set; }
    /// <summary>Where a line can end inside a word, for paragraphs that keep styled words. Null follows the Unicode rules.</summary>
    internal Func<string, CancellationToken, IReadOnlyList<int>>? WordBreaks { get; set; }
    // A comma or full stop behind an East Asian letter may reach over the end of a line.
    internal bool HangsPunctuation { get; set; }
    // The baseline's share of the line height below the top of each line; null centers the glyph box in the line.
    internal double? BaselineRatio { get; set; }
    // Size of the paragraph mark, which raises the last line when it is the largest on it.
    internal double EndMarkFontSize { get; set; }
    // A native region has already selected these exclusive source endpoints.
    // Reflowing its shortened last word could change that selection.
    internal OfficeRichTextFlowPlan? NativeFlowPlan { get; set; }
    internal OfficeRichTextHyphenation? Hyphenation { get; set; }
    /// <summary>Creates a paragraph with independent alignment, line spacing, margins and indentation.</summary>
    /// <param name="runs">Styled inline content. The collection and runs are copied.</param>
    /// <param name="alignment">Horizontal alignment within the paragraph's margins.</param>
    /// <param name="lineSpacing">Optional line spacing: a multiple of each line's text extent, an exact height or a minimum
    /// height. Null uses the shared default of 1.2 times the text extent. Heights are read in points, which are the drawing's units.</param>
    /// <param name="margins">Nonnegative paragraph insets. Adjacent vertical margins are added.</param>
    /// <param name="indent">Offsets of the first and subsequent visual lines.</param>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public OfficeRichTextParagraph(IReadOnlyList<OfficeRichTextRun> runs,
#pragma warning restore RS0026
        OfficeAlignment alignment = OfficeAlignment.Left, OfficeLineSpacing? lineSpacing = null,
        OfficeTextPadding? margins = null, OfficeTextParagraphIndent? indent = null) {
        ArgumentNullException.ThrowIfNull(runs);
        if (!Enum.IsDefined(typeof(OfficeAlignment), alignment)) throw new ArgumentOutOfRangeException(nameof(alignment));
        if (lineSpacing is OfficeLineSpacing spacing && (spacing.MultipleValue is <= 0D || spacing.Height is OfficeLength height && height <= OfficeLength.Zero))
            throw new ArgumentOutOfRangeException(nameof(lineSpacing), "Line spacing must be positive.");
        if (runs.Count > OfficeTextLayoutEngine.MaximumLayoutTextRuns) throw new ArgumentException("Paragraph exceeds the shared run limit.", nameof(runs));
        var copied = new List<OfficeRichTextRun>(runs.Count);
        int characters = 0;
        foreach (OfficeRichTextRun run in runs) {
            if (run == null) throw new ArgumentException("Paragraph runs cannot contain null entries.", nameof(runs));
            if (run.Text.Length > OfficeTextLayoutEngine.MaximumLayoutTextCharacters - characters)
                throw new ArgumentException("Paragraph exceeds the shared character limit.", nameof(runs));
            characters += run.Text.Length;
            copied.Add(CopyRun(run));
        }
        Runs = new ReadOnlyCollection<OfficeRichTextRun>(copied);
        Alignment = alignment; LineSpacing = lineSpacing;
        Margins = margins ?? OfficeTextPadding.Empty;
        Indent = indent ?? OfficeTextParagraphIndent.Empty;
    }

    /// <summary>Creates a paragraph with a separately styled label and independent continuation indentation.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public OfficeRichTextParagraph(IReadOnlyList<OfficeRichTextRun> runs, OfficeTextParagraphLabel label,
#pragma warning restore RS0026
        OfficeAlignment alignment = OfficeAlignment.Left, OfficeLineSpacing? lineSpacing = null,
        OfficeTextPadding? margins = null, OfficeTextParagraphIndent? indent = null)
        : this(runs, alignment, lineSpacing, margins, indent) {
        ArgumentNullException.ThrowIfNull(label);
        int characters = label.Run.Text.Length;
        foreach (OfficeRichTextRun run in Runs) characters = checked(characters + run.Text.Length);
        if (characters > OfficeTextLayoutEngine.MaximumLayoutTextCharacters || Runs.Count >= OfficeTextLayoutEngine.MaximumLayoutTextRuns)
            throw new ArgumentException("Labelled paragraph exceeds the shared text limit.", nameof(label));
        Label = label.WithRun(label.Run);
    }

    /// <summary>Snapshot of styled inline content.</summary>
    public IReadOnlyList<OfficeRichTextRun> Runs { get; }
    /// <summary>Horizontal alignment within the paragraph's margins.</summary>
    public OfficeAlignment Alignment { get; }

    /// <summary>The physical alignment: Start and End follow the base direction of the first strong character.</summary>
    internal OfficeAlignment DirectionalAlignment {
        get {
            if (Alignment is not (OfficeAlignment.Start or OfficeAlignment.End)) return Alignment;
            foreach (OfficeRichTextRun run in Runs) {
                OfficeTextDirection direction = OfficeTextElements.ResolveBaseDirection(run.Text);
                if (direction != OfficeTextDirection.Auto) {
                    return OfficeAlignmentResolver.ToPhysical(Alignment, direction == OfficeTextDirection.RightToLeft);
                }
            }
            return OfficeAlignmentResolver.ToPhysical(Alignment, rightToLeft: false);
        }
    }
    /// <summary>Line spacing, or null for the shared default of 1.2 times each line's text extent.</summary>
    public OfficeLineSpacing? LineSpacing { get; }
    // The layout works in drawing units, which are points: an exact height, a minimum height, or a multiple.
    internal double? LineHeight => LineSpacing is { Rule: OfficeLineSpacingRule.Exact, Height: OfficeLength height } ? height.ToPoints() : null;
    internal double? MinimumLineHeight => LineSpacing is { Rule: OfficeLineSpacingRule.AtLeast, Height: OfficeLength height } ? height.ToPoints() : null;
    internal double? LineHeightFactor => LineSpacing?.MultipleValue;
    /// <summary>Paragraph insets; adjacent vertical margins are added.</summary>
    public OfficeTextPadding Margins { get; }
    /// <summary>First-line and continuation-line offsets.</summary>
    public OfficeTextParagraphIndent Indent { get; }
    /// <summary>Optional list label, painted once on the first visual line.</summary>
    public OfficeTextParagraphLabel? Label { get; }

    /// <summary>Optional measured tab settings. Null retains the legacy space-expansion behavior.</summary>
    public OfficeTextTabStops? TabStops { get; private set; }
    /// <summary>Whether an adapter's automatic word hyphenation is suppressed for this paragraph. False is the default; null means a native adapter encountered an unassessed setting. Ordinary drawing does not enable automatic hyphenation implicitly.</summary>
    public bool? SuppressAutomaticHyphenation { get; internal set; } = false;

    /// <summary>Returns an independent paragraph with automatic word hyphenation suppressed or allowed.</summary>
    public OfficeRichTextParagraph WithAutomaticHyphenationSuppressed(bool suppressed) {
        var copy = WithTabStops(TabStops);
        copy.SuppressAutomaticHyphenation = suppressed;
        if (suppressed != SuppressAutomaticHyphenation) copy.NativeFlowPlan = null;
        return copy;
    }

    /// <summary>Returns an independent paragraph with these tab settings; null restores legacy tab expansion.</summary>
    public OfficeRichTextParagraph WithTabStops(OfficeTextTabStops? tabStops) {
        var copy = Label == null ? new OfficeRichTextParagraph(Runs, Alignment, LineSpacing, Margins, Indent) :
            new OfficeRichTextParagraph(Runs, Label, Alignment, LineSpacing, Margins, Indent);
        copy.TabStops = tabStops;
        copy.SuppressAutomaticHyphenation = SuppressAutomaticHyphenation;
        copy.Hyphenation = Hyphenation;
        copy.ContinuesInNextRegion = ContinuesInNextRegion;
        copy.UsesPublisherFontMetrics = UsesPublisherFontMetrics;
        copy.KeepsFractionalAdvances = KeepsFractionalAdvances;
        copy.UsesPublisherKerningContext = UsesPublisherKerningContext;
        copy.KeepsStyledWords = KeepsStyledWords;
        copy.WordBreaks = WordBreaks;
        copy.HangsPunctuation = HangsPunctuation;
        copy.BaselineRatio = BaselineRatio;
        copy.EndMarkFontSize = EndMarkFontSize;
        copy.NativeFlowPlan = ReferenceEquals(tabStops, TabStops) ? NativeFlowPlan : null;
        return copy;
    }

    internal static OfficeRichTextRun CopyRun(OfficeRichTextRun run) => new OfficeRichTextRun(
        run.FontSizePoints, run.Text, run.Color, run.Bold, run.Italic, run.Underline, run.FontFamily,
        run.Strikethrough, run.BackgroundColor, run.UnderlineStyle, run.StrikethroughStyle,
        run.Baseline, run.ParagraphIndent) { AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId, LinkUri = run.LinkUri, LinkDestinationName = run.LinkDestinationName, DecorationColor = run.DecorationColor };
}
