using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// The shading and borders of a paragraph in a table cell. Neighbouring paragraphs with the same borders and indents share
    /// one box. Without borders, the shading of a paragraph covers the space to a shaded neighbour with the same indents.
    /// </summary>
    private static PdfCore.PdfTableCellParagraphFrame? CreateNativeCellParagraphFrame(WordParagraph paragraph, WordParagraph finalParagraph,
        WordParagraph? previous, WordParagraph? next, NativeTableStyleDefaults tableStyleDefaults, out double separatorSpace) {
        separatorSpace = 0D;
        NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(finalParagraph);
        OfficeColor? background = ParseNativeColor(GetNativeEffectiveParagraphShadingFill(finalParagraph));
        bool joinsPrevious = previous != null && JoinsNativeCellParagraphFrames(previous, paragraph, tableStyleDefaults);
        bool joinsNext = next != null && JoinsNativeCellParagraphFrames(finalParagraph, next, tableStyleDefaults);
        PdfCore.PdfTableCellParagraphRule? separator = joinsPrevious ? CreateNativeCellParagraphRule(borders.Between) : null;
        // The line between two paragraphs has its space on both sides, and the box is open above it.
        separatorSpace = separator?.Space ?? 0D;
        var frame = new PdfCore.PdfTableCellParagraphFrame {
            Background = background,
            Top = joinsPrevious ? separator : CreateNativeCellParagraphRule(borders.Top),
            Bottom = joinsNext ? null : CreateNativeCellParagraphRule(borders.Bottom),
            Left = CreateNativeCellParagraphRule(borders.Left),
            Right = CreateNativeCellParagraphRule(borders.Right),
            JoinsPrevious = joinsPrevious && separator == null,
            JoinsNext = joinsNext,
            IsTextFrame = IsNativeFrameCopy(finalParagraph),
            SideOutset = NativeParagraphBorderHorizontalGapPoints
        };
        return background.HasValue || frame.Top != null || frame.Bottom != null || frame.Left != null || frame.Right != null ? frame : null;
    }

    private static bool JoinsNativeCellParagraphFrames(WordParagraph first, WordParagraph second, NativeTableStyleDefaults tableStyleDefaults) {
        NativeParagraphBorders borders = GetNativeEffectiveParagraphBorders(first), other = GetNativeEffectiveParagraphBorders(second);
        if (!Match(borders.Top, other.Top) || !Match(borders.Right, other.Right) || !Match(borders.Bottom, other.Bottom) ||
            !Match(borders.Left, other.Left) || !Match(borders.Between, other.Between)) return false;
        if (!TakesRoom(borders.Top) && !TakesRoom(borders.Right) && !TakesRoom(borders.Bottom) && !TakesRoom(borders.Left) && !TakesRoom(borders.Between) && (!ParseNativeColor(GetNativeEffectiveParagraphShadingFill(first)).HasValue ||
            !ParseNativeColor(GetNativeEffectiveParagraphShadingFill(second)).HasValue)) return false;
        return ResolveEdges(first) == ResolveEdges(second);

        bool TakesRoom(NativeParagraphBorderSide side) => CreateNativeCellParagraphRule(side) != null;
        bool Match(NativeParagraphBorderSide side, NativeParagraphBorderSide same) => NativeParagraphBordersMatch(side, same) &&
            (HasNativeBorder(side.Style) || (CreateNativeCellParagraphRule(side)?.Space ?? 0D) == (CreateNativeCellParagraphRule(same)?.Space ?? 0D));

        (double Start, double End, bool FromRight) ResolveEdges(WordParagraph paragraph) {
            (double left, double right, double firstLine) = ResolveNativeTableCellParagraphIndentation(paragraph, tableStyleDefaults,
                WordDocumentTraversal.GetListInfo(paragraph) != null);
            return (Math.Round(left + Math.Min(0D, firstLine), 3), Math.Round(right, 3), IsNativeBiDiParagraph(paragraph));
        }
    }

    private static PdfCore.PdfTableCellParagraphRule? CreateNativeCellParagraphRule(NativeParagraphBorderSide border) {
        double space = Math.Min(border.Space ?? 0D, MaxNativeParagraphBorderSpacingPoints);
        if (!HasNativeBorder(border.Style)) {
            // The style "none" draws no line and keeps its distance from the text. A "nil" border has neither.
            return border.Style == "none" && space > 0D ? new PdfCore.PdfTableCellParagraphRule(space, Array.Empty<double>(), OfficeColor.Black) : null;
        }
        // A border without a size is the thinnest line of the device and takes no room.
        double[] strokes = border.Size.HasValue ? GetNativeBorderStrokes(border) : new[] { 0D };
        return new PdfCore.PdfTableCellParagraphRule(space, strokes,
            ParseNativeColor(NormalizeNativeBorderColor(border.ColorHex)) ?? OfficeColor.Black);
    }
}
