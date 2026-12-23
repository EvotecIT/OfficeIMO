using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Matching adjacent paragraphs share the outer border and one optional separator.</summary>
    private static void JoinNativeParagraphBorderGroup(WordParagraph paragraph, NativeParagraphBorders borders,
        PdfCore.PdfPanelStyle style) {
        if (!HasNativeParagraphBorder(borders)) return;
        bool previous = HasNativeMatchingBorderNeighbor(paragraph, borders, next: false);
        bool next = HasNativeMatchingBorderNeighbor(paragraph, borders, next: true);
        if (!previous && !next) return;
        // Each explicit side is already mapped. A uniform fallback would restore
        // a top or bottom edge that the shared frame deliberately suppresses.
        style.BorderColor = null;
        style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0D);
        double separatorWidth = HasNativeBorder(borders.Between.Style) ? (borders.Between.Size ?? 4U) / 8D : 0D;
        if (previous) {
            style.TopBorder = null;
            OfficeXmlNode previousSource = paragraph.Node().PreviousSibling;
            NativeParagraphBorderSide previousSeparator = GetNativeEffectiveParagraphBorders(paragraph._document.ParagraphView(previousSource)).Between;
            double previousWidth = HasNativeBorder(previousSeparator.Style) ? (previousSeparator.Size ?? 4U) / 8D : 0D;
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
            OfficeXmlNode nextSource = paragraph.Node().NextSibling;
            NativeParagraphBorderSide nextSeparator = GetNativeEffectiveParagraphBorders(paragraph._document.ParagraphView(nextSource)).Between;
            double nextSpace = HasNativeBorder(nextSeparator.Style)
                ? Math.Min(nextSeparator.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints) : 0D;
            style.BorderContinuesWithNext = true;
            style.BottomBorder = CreateNativePanelBorder(borders.Between);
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

    private static bool HasNativeMatchingBorderNeighbor(WordParagraph paragraph, NativeParagraphBorders borders, bool next) {
        OfficeXmlNode source = paragraph.Node();
        if (source.IsNone || !HasNativeParagraphBorder(borders) || !CanJoinNativeParagraphBorderGroup(paragraph)) return false;
        OfficeXmlNode neighborSource = next ? source.NextSibling : source.PreviousSibling;
        if (!neighborSource.IsW("p")) return false;
        WordParagraph neighbor = paragraph._document.ParagraphView(neighborSource);
        WordParagraph first = next ? paragraph : neighbor;
        WordParagraph second = next ? neighbor : paragraph;
        if (!CanJoinNativeParagraphBorderGroup(neighbor) || HasNativePageBreakBefore(second) ||
            first.Node().WChild("pPr").WChild("sectPr").Exists ||
            HasNativeParagraphBorderFlowBreak(first) || HasNativeParagraphBorderFlowBreak(second)) return false;
        NativeParagraphBorders other = GetNativeEffectiveParagraphBorders(neighbor);
        if (!HasNativeParagraphBorder(other)) return false;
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
            WordDocumentTraversal.GetListInfo(neighbor) != null) return false;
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
        paragraph.DescendantElements(WordXml.W, "t").Any(text => !string.IsNullOrEmpty(text.InnerText));

    // A picture standing in the text is content of its paragraph like a word is.
    private static bool HasNativeBorderGroupPicture(OfficeXmlNode paragraph) =>
        paragraph.DescendantElements(WordXml.W, "drawing").Any(drawing => drawing.Child(WordXml.Wp, "inline").Exists);

    private static bool CanJoinNativeParagraphBorderGroup(WordParagraph paragraph) =>
        paragraph.Node() is { Exists: true } source && (HasNativeBorderGroupText(source) || HasNativeBorderGroupPicture(source) || DrawsNativeEmptyParagraphPanel(paragraph)) &&
        GetHeadingLevel(paragraph) == 0 &&
        // Mixed text boxes emit separate flow segments. Numbering can use a list
        // block or change the frame indents after paragraph style resolution.
        // Neither route currently owns a compatible shared paragraph frame.
        !source.HasDescendant(WordXml.W, "txbxContent") && WordDocumentTraversal.GetListInfo(paragraph) == null;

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

    /// <summary>
    /// A bottom border set to "none" draws nothing but still keeps its space below the text. Matching paragraphs share
    /// it as they share a drawn border: only the last of them keeps the space.
    /// </summary>
    private static double GetNativeUndrawnBottomBorderSpace(WordParagraph paragraph) {
        NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(paragraph);
        if (borders.Bottom is not { Style: "none", Space: > 0U } || HasNativeParagraphBorder(borders)) return 0D;
        OfficeXmlNode source = paragraph.Node().NextSibling;
        if (source.IsW("p")) {
            WordParagraph next = paragraph._document.ParagraphView(source);
            NativeParagraphStyleDefaults defaults = GetNativeParagraphStyleDefaults(paragraph), nextDefaults = GetNativeParagraphStyleDefaults(next);
            if (GetNativeEffectiveParagraphBorders(next) == borders &&
                ResolveNativeParagraphBorderGroupLeft(paragraph, defaults) == ResolveNativeParagraphBorderGroupLeft(next, nextDefaults) &&
                (paragraph.IndentEnd?.ToPoints() ?? defaults.RightIndent ?? 0D) == (next.IndentEnd?.ToPoints() ?? nextDefaults.RightIndent ?? 0D)) return 0D;
        }
        return Math.Min(borders.Bottom.Space!.Value, MaxNativeParagraphBorderSpacingPoints);
    }

    private static double ResolveNativeParagraphBorderGroupLeft(WordParagraph paragraph, NativeParagraphStyleDefaults defaults) {
        double firstLine = paragraph.HangingIndent?.ToPoints() is { } hanging ? -hanging :
            paragraph.FirstLineIndent?.ToPoints() ?? defaults.FirstLineIndent ?? 0D;
        return (paragraph.IndentStart?.ToPoints() ?? defaults.LeftIndent ?? 0D) + Math.Min(firstLine, 0D);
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
