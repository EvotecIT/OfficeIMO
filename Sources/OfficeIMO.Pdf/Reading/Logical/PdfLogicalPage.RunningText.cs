namespace OfficeIMO.Pdf;

public sealed partial class PdfLogicalPage {
    private const double RunningTextPageShare = 0.25D;

    /// <summary>
    /// Returns the lines printed above and below the page body as running text: lines the read classified as a header
    /// or footer, and artifact-marked text the read left out. Artifact text between body lines, such as a watermark,
    /// is not returned.
    /// </summary>
    internal PdfLogicalRunningText GetRunningText() {
        var header = new List<PdfLogicalTextBlock>();
        var footer = new List<PdfLogicalTextBlock>();
        if (RotationDegrees != 0) return new PdfLogicalRunningText(header, footer, 0);
        double bodyTop = double.NegativeInfinity, bodyBottom = double.PositiveInfinity;
        foreach (PdfLogicalTextBlock block in TextBlocks) {
            if (block.Kind == PdfLogicalElementKind.Header) header.Add(block);
            else if (block.Kind == PdfLogicalElementKind.Footer) footer.Add(block);
            else {
                bodyTop = Math.Max(bodyTop, block.BaselineY);
                bodyBottom = Math.Min(bodyBottom, block.BaselineY);
            }
        }

        PdfPageBox? box = Geometry.EffectiveBox;
        double bottom = box?.Bottom ?? 0D;
        double height = box?.Height ?? Height;
        double left = box?.Left ?? 0D;
        double width = box?.Width ?? Width;
        int artifactSpans = 0;
        // Printer's notes outside the crop box are not part of the page.
        PdfTextSpan[] level = OmittedArtifactTextSpans.Select(static span => span.WithPageFontSize()).Where(span => Math.Abs(span.RotationDegrees) <= 0.5D &&
            span.Y >= bottom && span.Y <= bottom + height && span.X >= left - span.FontSize && span.X <= left + width).ToArray();
        foreach (TextLayoutEngine.TextLine line in TextLayoutEngine.BuildLines(level)) {
            string text = line.Text.Trim();
            if (text.Length == 0) continue;
            bool isHeader = line.Y > bodyTop && line.Y >= bottom + height * (1D - RunningTextPageShare);
            if (!isHeader && !(line.Y < bodyBottom && line.Y <= bottom + height * RunningTextPageShare)) continue;
            (isHeader ? header : footer).Add(new PdfLogicalTextBlock(PageNumber,
                isHeader ? PdfLogicalElementKind.Header : PdfLogicalElementKind.Footer,
                text, line.XStart, line.XEnd, line.Y, line.Spans.Max(static span => span.FontSize), line.Spans));
            artifactSpans += line.Spans.Count;
        }
        return new PdfLogicalRunningText(header, footer, artifactSpans);
    }
}

/// <summary>Running header and footer lines of one page, in no particular order.</summary>
internal sealed class PdfLogicalRunningText {
    internal PdfLogicalRunningText(List<PdfLogicalTextBlock> header, List<PdfLogicalTextBlock> footer, int artifactSpanCount) {
        Header = header;
        Footer = footer;
        ArtifactSpanCount = artifactSpanCount;
    }

    internal List<PdfLogicalTextBlock> Header { get; }
    internal List<PdfLogicalTextBlock> Footer { get; }
    /// <summary>Number of artifact-marked spans among the lines.</summary>
    internal int ArtifactSpanCount { get; }
    internal bool IsEmpty => Header.Count == 0 && Footer.Count == 0;
}
