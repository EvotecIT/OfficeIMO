using OfficeIMO.OpenDocument;

namespace OfficeIMO.Word.OpenDocument;

public static partial class WordOdtConverterExtensions {
    private static int CountNonSolidTextDecorations(OdtDocument document) {
        int count = document.ContentBlocks.Sum(block => block.Paragraph != null
            ? CountNonSolidTextDecorations(block.Paragraph)
            : EnumerateTableParagraphs(block.Table!).Sum(CountNonSolidTextDecorations));
        count += EnumerateOdtHeaderFooters(document.PageLayout)
            .Where(part => part.IsDisplayed)
            .Sum(part => part.Paragraphs.Sum(CountNonSolidTextDecorations));
        return count;
    }

    private static int CountUnsupportedWritingModes(OdtDocument document) {
        int count = document.ContentBlocks.Sum(block => block.Paragraph != null
            ? IsUnsupportedWritingMode(block.Paragraph.WritingMode) ? 1 : 0
            : EnumerateTableParagraphs(block.Table!).Count(paragraph => IsUnsupportedWritingMode(paragraph.WritingMode)));
        count += EnumerateOdtHeaderFooters(document.PageLayout)
            .Where(part => part.IsDisplayed)
            .Sum(part => part.Paragraphs.Count(paragraph => IsUnsupportedWritingMode(paragraph.WritingMode)));
        return count;
    }

    private static bool IsUnsupportedWritingMode(string? writingMode) =>
        !string.IsNullOrWhiteSpace(writingMode)
        && !string.Equals(writingMode, "lr", StringComparison.OrdinalIgnoreCase)
        && !string.Equals(writingMode, "lr-tb", StringComparison.OrdinalIgnoreCase)
        && !string.Equals(writingMode, "rl", StringComparison.OrdinalIgnoreCase)
        && !string.Equals(writingMode, "rl-tb", StringComparison.OrdinalIgnoreCase);

    private static int CountNonSolidTextDecorations(OdtParagraph paragraph) {
        int count = RequiresDecorationApproximation(
            paragraph.NativeUnderlineStyle,
            paragraph.NativeUnderlineType,
            paragraph.NativeLineThroughStyle) ? 1 : 0;
        return count + CountNonSolidTextDecorations(paragraph.InlineNodes);
    }

    private static int CountNonSolidTextDecorations(IReadOnlyList<OdtInlineNode> nodes) {
        int count = 0;
        foreach (OdtInlineNode node in nodes) {
            if (node.Span is OdtSpan span &&
                RequiresDecorationApproximation(span.NativeUnderlineStyle, span.NativeUnderlineType, span.NativeLineThroughStyle)) count++;
            if (node.Hyperlink is OdtHyperlink hyperlink &&
                RequiresDecorationApproximation(hyperlink.NativeUnderlineStyle, hyperlink.NativeUnderlineType, hyperlink.NativeLineThroughStyle)) count++;
            count += CountNonSolidTextDecorations(node.Children);
        }
        return count;
    }

    private static bool RequiresDecorationApproximation(
        OdfTextDecorationStyle? underlineStyle,
        OdfTextDecorationType? underlineType,
        OdfTextDecorationStyle? lineThroughStyle) =>
        lineThroughStyle is not (null or OdfTextDecorationStyle.None or OdfTextDecorationStyle.Solid) ||
        underlineType == OdfTextDecorationType.Double &&
        underlineStyle is not (null or OdfTextDecorationStyle.None or OdfTextDecorationStyle.Solid or OdfTextDecorationStyle.Wave);
}
