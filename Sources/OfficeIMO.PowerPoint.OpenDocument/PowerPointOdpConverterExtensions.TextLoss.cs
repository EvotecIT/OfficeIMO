using OfficeIMO.OpenDocument;

namespace OfficeIMO.PowerPoint.OpenDocument;

public static partial class PowerPointOdpConverterExtensions {
    private static int CountNonSolidTextDecorations(OdpDocument presentation) {
        int count = 0;
        foreach (OdpSlide slide in presentation.Slides) {
            foreach (OdpShape shape in slide.Shapes) {
                if (shape is OdpTextBox textBox) {
                    count += textBox.Paragraphs.Sum(CountNonSolidTextDecorations);
                } else if (shape is OdpTable table) {
                    count += table.Rows.Sum(row => row.Cells.Sum(cell =>
                        cell.Paragraphs.Sum(CountNonSolidTextDecorations)));
                }
            }
            if (slide.SpeakerNotes != null) {
                count += slide.SpeakerNotes.Paragraphs.Sum(CountNonSolidTextDecorations);
            }
        }
        return count;
    }

    private static int CountNonSolidTextDecorations(OdpParagraph paragraph) {
        int count = RequiresDecorationApproximation(
            paragraph.NativeUnderlineStyle,
            paragraph.NativeUnderlineType,
            paragraph.NativeLineThroughStyle) ? 1 : 0;
        return count + CountNonSolidTextDecorations(paragraph.InlineNodes);
    }

    private static int CountNonSolidTextDecorations(IReadOnlyList<OdpInlineNode> nodes) {
        int count = 0;
        foreach (OdpInlineNode node in nodes) {
            if (node.Run is OdpRun run &&
                RequiresDecorationApproximation(run.NativeUnderlineStyle, run.NativeUnderlineType, run.NativeLineThroughStyle)) count++;
            if (node.Hyperlink is OdpHyperlink hyperlink &&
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
