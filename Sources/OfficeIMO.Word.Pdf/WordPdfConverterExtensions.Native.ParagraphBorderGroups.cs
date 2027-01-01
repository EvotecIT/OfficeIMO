using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>The parts of the paragraph that page and column breaks are splitting now, with the paragraph they come from.</summary>
    private static readonly System.Threading.AsyncLocal<NativeBrokenParagraph?> CurrentNativeBrokenParagraph = new();

    private sealed class NativeBrokenParagraph : IDisposable {
        private readonly NativeBrokenParagraph? _previous = CurrentNativeBrokenParagraph.Value;

        internal NativeBrokenParagraph(OfficeXmlNode source) {
            Source = source;
            CurrentNativeBrokenParagraph.Value = this;
        }

        internal OfficeXmlNode Source { get; }
        internal OfficeXmlNode Part { get; private set; }
        internal bool FollowsPart { get; private set; }
        internal bool PrecedesPart { get; private set; }

        internal void Draw(WordParagraph part, bool followsPart, bool precedesPart) =>
            (Part, FollowsPart, PrecedesPart) = (part.Node(), followsPart, precedesPart);

        public void Dispose() => CurrentNativeBrokenParagraph.Value = _previous;
    }

    // What borders a paragraph on one side: the element beside it, or for a part of a broken paragraph the part beyond the break.
    private static OfficeXmlNode GetNativeBorderNeighbor(OfficeXmlNode paragraph, bool next, out bool sameParagraph) {
        sameParagraph = false;
        if (CurrentNativeBrokenParagraph.Value is { } broken && broken.Part.Exists && broken.Part == paragraph) {
            paragraph = broken.Source;
            sameParagraph = next ? broken.PrecedesPart : broken.FollowsPart;
            if (sameParagraph) return paragraph;
        }
        return next ? paragraph.NextSibling : paragraph.PreviousSibling;
    }

    private static WordParagraph GetNativeBrokenSource(WordParagraph paragraph) =>
        CurrentNativeBrokenParagraph.Value is { } broken && broken.Part.Exists && broken.Part == paragraph.Node()
            ? paragraph._document.ParagraphView(broken.Source) : paragraph;

    /// <summary>Matching adjacent paragraphs share the outer border and one optional separator, also across page and column breaks.</summary>
    private static void JoinNativeParagraphBorderGroup(WordParagraph paragraph, NativeParagraphBorders borders,
        PdfCore.PdfPanelStyle style) {
        bool previous = HasNativeMatchingBorderNeighbor(paragraph, borders, next: false);
        style.JoinsPrevious = previous;
        if (!HasNativeParagraphBorder(borders)) return;
        bool next = HasNativeMatchingBorderNeighbor(paragraph, borders, next: true);
        if (!previous && !next) return;
        // Each explicit side is already mapped. A uniform fallback would restore
        // a top or bottom edge that the shared frame deliberately suppresses.
        style.BorderColor = null;
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0D);
        if (previous) {
            style.TopBorder = null;
            OfficeXmlNode previousSource = GetNativeBorderNeighbor(paragraph.Node(), next: false, out bool sameParagraph);
            NativeParagraphBorderSide previousSeparator = sameParagraph ? default
                : GetNativeEffectiveParagraphBorders(paragraph._document.ParagraphView(previousSource)).Between;
            double previousWidth = HasNativeBorder(previousSeparator.Style) ? GetNativeBorderThickness(previousSeparator) : 0D;
            double previousSpace = HasNativeBorder(previousSeparator.Style)
                ? Math.Min(previousSeparator.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints) : 0D;
            style.PaddingTopOverride = previousSpace + previousWidth / 2D;
            style.FrameStartPaddingTopOverride = previousSpace + previousWidth;
            style.FrameStartTopBorder = CreateNativePanelBorder(previousSeparator);
            if (style.FrameStartTopBorder is { } frameStartBorder) frameStartBorder.Offset = global::OfficeIMO.OfficeLength.Points(-previousWidth / 2D);
            // The group's final outer edge closes the joined frame. Unlike an
            // intermediate separator, its full closing decoration must fit.
            if (!next) style.AllowTrailingPaddingOverflow = false;
        }
        if (next) {
            OfficeXmlNode nextSource = GetNativeBorderNeighbor(paragraph.Node(), next: true, out bool sameParagraph);
            NativeParagraphBorderSide separatorSide = sameParagraph ? default : borders.Between;
            double separatorWidth = HasNativeBorder(separatorSide.Style) ? GetNativeBorderThickness(separatorSide) : 0D;
            NativeParagraphBorderSide nextSeparator = sameParagraph ? default
                : GetNativeEffectiveParagraphBorders(paragraph._document.ParagraphView(nextSource)).Between;
            double nextSpace = HasNativeBorder(nextSeparator.Style)
                ? Math.Min(nextSeparator.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints) : 0D;
            style.BorderContinuesWithNext = true;
            style.BottomBorder = CreateNativePanelBorder(separatorSide);
            if (style.BottomBorder is { } separator) separator.Offset = global::OfficeIMO.OfficeLength.Points(0D);
            // The preceding paragraph supplies the stroke; the following
            // paragraph supplies the space above that stroke. The preceding
            // space is reserved below it by the following paragraph's panel.
            style.PaddingBottomOverride = nextSpace + separatorWidth / 2D;
            // Modern layout may overflow the trailing stroke, but reserves its
            // text-to-border space. Legacy layout also reserves half the stroke.
            style.FragmentBottomInset = global::OfficeIMO.OfficeLength.Points(UsesModernNativeWordLayout(paragraph._document)
                ? nextSpace : nextSpace + separatorWidth / 2D);
        }
    }

    // Paragraphs without any border join too when both have a fill, whatever its colour.
    private static bool HasNativeMatchingBorderNeighbor(WordParagraph paragraph, NativeParagraphBorders borders, bool next) {
        OfficeXmlNode source = paragraph.Node();
        // Parts of one paragraph on both sides of a break join whenever they have a border or a fill.
        if (source.IsNone || !CanJoinNativeParagraphBorderGroup(paragraph)) return false;
        OfficeXmlNode neighborSource = GetNativeBorderNeighbor(source, next, out bool sameParagraph);
        if (sameParagraph) return HasNativeParagraphBorder(borders) || ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph)).HasValue;
        if (!neighborSource.IsW("p")) return false;
        paragraph = GetNativeBrokenSource(paragraph);
        WordParagraph neighbor = paragraph._document.ParagraphView(neighborSource);
        WordParagraph first = next ? paragraph : neighbor;
        WordParagraph second = next ? neighbor : paragraph;
        if (!CanJoinNativeParagraphBorderGroup(neighbor) || HasNativePageBreakBefore(second) ||
            first.Node().WChild("pPr").WChild("sectPr").Exists) return false;
        NativeParagraphBorders other = GetNativeEffectiveParagraphBorders(neighbor);
        if (!HasNativeParagraphBorder(borders) && !HasNativeParagraphBorder(other) &&
            (!ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph)).HasValue ||
            !ParseNativeColor(GetNativeEffectiveParagraphShadingFill(neighbor)).HasValue)) return false;
        if (!NativeParagraphBordersMatch(borders.Top, other.Top) || !NativeParagraphBordersMatch(borders.Right, other.Right) ||
            !NativeParagraphBordersMatch(borders.Bottom, other.Bottom) || !NativeParagraphBordersMatch(borders.Left, other.Left)) return false;
        NativeParagraphStyleDefaults currentDefaults = GetNativeParagraphStyleDefaults(paragraph);
        NativeParagraphStyleDefaults neighborDefaults = GetNativeParagraphStyleDefaults(neighbor);
        return ResolveNativeParagraphBorderGroupLeft(paragraph, currentDefaults) ==
                ResolveNativeParagraphBorderGroupLeft(neighbor, neighborDefaults) &&
            (paragraph.IndentEnd?.ToPoints() ?? currentDefaults.RightIndent ?? 0D) ==
                (neighbor.IndentEnd?.ToPoints() ?? neighborDefaults.RightIndent ?? 0D);
    }

    // An empty paragraph drawn as a bottom rule belongs to the border group of a matching paragraph beside it,
    // and only the last paragraph of the group draws the rule.
    private static bool HasNativeMatchingRuleAfter(WordParagraph paragraph, NativeParagraphBorders borders) {
        OfficeXmlNode source = paragraph.Node();
        bool empty = !HasNativeBorderGroupText(source);
        if (source.IsNone || !empty && !CanJoinNativeParagraphBorderGroup(paragraph) || !HasNativeOnlyBottomParagraphBorder(borders) || source.WChild("pPr").WChild("sectPr").Exists ||
            HasNativeParagraphBorderFlowBreak(paragraph)) return false;
        OfficeXmlNode neighborSource = source.NextSibling;
        // A section mark is never drawn, so it cannot carry the group's closing rule.
        if (!neighborSource.IsW("p") || IsSectionMarkOnly(neighborSource) || !empty && HasNativeBorderGroupText(neighborSource) ||
            neighborSource.HasDescendant(WordXml.W, "drawing") || neighborSource.HasDescendant(WordXml.W, "pict")) return false;
        WordParagraph neighbor = paragraph._document.ParagraphView(neighborSource);
        // A neighbour with a page or column break is consumed as a flow break, so it would not draw the rule either.
        if (HasNativePageBreakBefore(neighbor) || HasNativeParagraphBorderFlowBreak(neighbor) ||
            WordDocumentTraversal.GetListInfo(neighbor) != null && !HasNativeRemovedNumber(neighbor)) return false;
        NativeParagraphBorders other = GetNativeEffectiveParagraphBorders(neighbor);
        if (!NativeParagraphBordersMatch(borders.Top, other.Top) || !NativeParagraphBordersMatch(borders.Right, other.Right) ||
            !NativeParagraphBordersMatch(borders.Bottom, other.Bottom) || !NativeParagraphBordersMatch(borders.Left, other.Left) ||
            !HasNativeOnlyBottomParagraphBorder(other)) return false;
        // Paragraphs with different indents have different border extents, so each keeps its own rule.
        NativeParagraphStyleDefaults currentDefaults = GetNativeParagraphStyleDefaults(paragraph);
        NativeParagraphStyleDefaults neighborDefaults = GetNativeParagraphStyleDefaults(neighbor);
        return ResolveNativeParagraphBorderGroupLeft(paragraph, currentDefaults) ==
                ResolveNativeParagraphBorderGroupLeft(neighbor, neighborDefaults) &&
            (paragraph.IndentEnd?.ToPoints() ?? currentDefaults.RightIndent ?? 0D) ==
                (neighbor.IndentEnd?.ToPoints() ?? neighborDefaults.RightIndent ?? 0D);
    }

    private static bool HasNativeParagraphBorderFlowBreak(WordParagraph paragraph) =>
        paragraph.Node().DescendantElements(WordXml.W, "br").Any(b => b.WAttr("type") is "page" or "column");

    private static bool HasNativeBorderGroupText(OfficeXmlNode paragraph) =>
        paragraph.DescendantElements(WordXml.W, "t").Any(text => !string.IsNullOrEmpty(text.InnerText)) ||
        // Deleted text is drawn while changes are shown.
        CurrentNativeReviewMarkup != null && paragraph.DescendantElements(WordXml.W, "delText").Any(text => !string.IsNullOrEmpty(text.InnerText));

    // A picture standing in the text is content of its paragraph like a word is.
    private static bool HasNativeBorderGroupPicture(OfficeXmlNode paragraph) =>
        paragraph.DescendantElements(WordXml.W, "drawing").Any(drawing => GetNativeInlinePictureFrame(drawing).Exists);

    private static bool CanJoinNativeParagraphBorderGroup(WordParagraph paragraph) =>
        paragraph.Node() is { Exists: true } source && (HasNativeBorderGroupText(source) || HasNativeBorderGroupPicture(source) || DrawsNativeEmptyParagraphPanel(paragraph) ||
            // Empty paragraphs with the same top border show it once, above the first of them.
            HasNativeOnlyTopParagraphBorder(GetNativeEffectiveParagraphBorders(paragraph)) && !IsSectionMarkOnly(source) && ShouldRenderNativeEmptyParagraphLineBox(paragraph)) &&
        // A heading's single line above or below is a rule of its own, not the edge of a frame.
        (GetHeadingLevel(paragraph) == 0 || WordDocumentTraversal.GetListInfo(paragraph) != null ||
            GetNativeEffectiveParagraphBorders(paragraph) is var borders && !HasNativeOnlyTopParagraphBorder(borders) && !HasNativeOnlyBottomParagraphBorder(borders)) &&
        // Mixed text boxes emit separate flow segments, which own no compatible shared paragraph frame.
        !source.HasDescendant(WordXml.W, "txbxContent");

    // A number that a tracked change removed is text at the paragraph's own indents, inside its own borders.
    private static bool HasNativeRemovedNumber(WordParagraph paragraph) =>
        WordDocumentTraversal.GetListInfo(paragraph) is { Revision: WordDocumentTraversal.ListRevision.Removed };

    // An empty paragraph paints a panel when side borders make it a visible piece of a box, or when it is
    // shaded without borders. Top and bottom edges alone are rules, which keep the empty line's own height.
    // A hidden or section-only mark draws nothing, so it can't carry a group edge either.
    private static bool DrawsNativeEmptyParagraphPanel(WordParagraph paragraph) {
        if (IsSectionMarkOnly(paragraph.Node()) || !ShouldRenderNativeEmptyParagraphLineBox(paragraph)) return false;
        NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
        if (HasNativeBorder(borders.Left.Style) || HasNativeBorder(borders.Right.Style) ||
            HasNativeBorder(borders.Top.Style) && HasNativeBorder(borders.Bottom.Style)) return true;
        return !HasNativeParagraphBorder(borders) && ParseNativeColor(GetNativeEffectiveParagraphShadingFill(paragraph)).HasValue;
    }

    // Rounded, because different indents that add up to the same edge differ in the last bits of their sums.
    private static double ResolveNativeParagraphBorderGroupLeft(WordParagraph paragraph, NativeParagraphStyleDefaults defaults) {
        if (WordDocumentTraversal.GetListInfo(paragraph) is { } list) {
            (double left, double first) = ResolveNativeListIndentation(paragraph, defaults, list);
            return Math.Round(left + Math.Min(first, 0D), 3);
        }
        double firstLine = paragraph.HangingIndent?.ToPoints() is { } hanging ? -hanging :
            paragraph.FirstLineIndent?.ToPoints() ?? defaults.FirstLineIndent ?? 0D;
        return Math.Round((paragraph.IndentStart?.ToPoints() ?? defaults.LeftIndent ?? 0D) + Math.Min(firstLine, 0D), 3);
    }

    private static bool NativeParagraphBordersMatch(NativeParagraphBorderSide first, NativeParagraphBorderSide second) {
        if (!HasNativeBorder(first.Style) || !HasNativeBorder(second.Style))
            return !HasNativeBorder(first.Style) && !HasNativeBorder(second.Style);
        return first.Style == second.Style && first.Shadow == second.Shadow && first.Frame == second.Frame &&
            (first.Size ?? 4U) == (second.Size ?? 4U) &&
            Math.Min(first.Space ?? 0U, 31U) == Math.Min(second.Space ?? 0U, 31U) &&
            string.Equals(NormalizeNativeBorderColor(first.ColorHex),
                NormalizeNativeBorderColor(second.ColorHex), StringComparison.OrdinalIgnoreCase);
    }
}
