using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private const int MaximumTextColumns = 16;

    /// <summary>How far the text is turned inside its shape, clockwise in degrees.</summary>
    private static double TextTurn(PowerPointTextBox textBox) => PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "vert") switch {
        "vert" or "eaVert" or "mongolianVert" => 90D,
        "vert270" => -90D,
        _ => 0D
    };

    private static void ReportStackedText(PowerPointTextBox textBox, List<OfficeDiagnostic> diagnostics) {
        string? message = PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "vert") switch {
            "wordArtVert" or "wordArtVertRtl" => "Rendered stacked PowerPoint letters as level text.",
            "mongolianVert" => "Rendered PowerPoint text whose lines go from left to right with lines from right to left.",
            "eaVert" when HasEastAsianLetters(textBox.Text) => "Rendered upright East Asian letters of vertical PowerPoint text turned.",
            _ => null
        };
        if (message != null) AddUnsupportedShapeDiagnostic(diagnostics, textBox, message, OfficeConversionLossKind.Approximation, "powerpoint-text-warp-approximated");
    }

    private static bool HasEastAsianLetters(string text) {
        for (int i = 0; i < text.Length; i++)
            if (OfficeUnicodeTextData.IsEastAsianWide(char.IsSurrogatePair(text, i) ? char.ConvertToUtf32(text, i++) : text[i])) return true;
        return false;
    }

    private static PowerPointTextColumns ResolveTextColumns(PowerPointTextBox textBox, double width, bool wrap) {
        int Read(string name) => int.TryParse(PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, name),
            NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? Math.Max(0, value) : 0;
        int count = wrap ? Math.Min(MaximumTextColumns, Read("numCol")) : 1;
        double gap = OfficeLength.Emus(Read("spcCol")).ToPoints(), column = count > 1 ? (width - gap * (count - 1)) / count : width;
        return count > 1 && column > 0D ? new PowerPointTextColumns(count, column, gap,
            PowerPointEffectiveRunStyleResolver.ResolveBodyAttribute(textBox, "rtlCol") is "1" or "true") : new PowerPointTextColumns(1, width, 0D);
    }

    /// <summary>
    /// Places paragraphs below each other and continues in the next column where one is full. Text that is too long for the frame runs
    /// over its edge in the last column, or by the same amount in every column as PowerPoint draws it.
    /// </summary>
    private static PowerPointTextFlow PlaceParagraphs(IReadOnlyList<PowerPointParagraphDrawing> paragraphs, PowerPointTextColumns columns, double height, bool evenly) {
        PowerPointTextFlow flow = PlaceParagraphs(paragraphs, columns, height);
        if (!evenly || columns.Count <= 1) return flow;
        double low = height, high = flow.Height;
        while (high - low > 0.01D) {
            double middle = (low + high) / 2D;
            PowerPointTextFlow candidate = PlaceParagraphs(paragraphs, columns, middle);
            if (candidate.Height <= middle + 0.001D) (high, flow) = (middle, candidate);
            else low = middle;
        }
        return flow;
    }

    private static PowerPointTextFlow PlaceParagraphs(IReadOnlyList<PowerPointParagraphDrawing> paragraphs, PowerPointTextColumns columns, double height) {
        var placed = new List<(PowerPointParagraphDrawing Paragraph, double X, double Y)>(paragraphs.Count);
        double y = 0D, flowHeight = 0D, paintedBottom = 0D;
        int column = 0, index = 0;
        foreach (PowerPointParagraphDrawing paragraph in paragraphs) {
            PowerPointParagraphDrawing rest = paragraph;
            double unused = ++index == paragraphs.Count ? paragraph.UnusedBelow : 0D;
            if (column == 0 || y > 0D) y += rest.SpaceBefore;
            while (column < columns.Count - 1 && y + rest.Height > height + 0.001D) {
                int fitting = 0;
                double used = y;
                while (fitting < rest.Lines.Count && used + rest.Lines[fitting].LineHeight <= height + 0.001D) used += rest.Lines[fitting++].LineHeight;
                // A column takes a line even when that is taller than the column.
                if (fitting == 0 && y <= 0D) fitting = 1;
                if (fitting >= rest.Lines.Count) break;
                if (fitting > 0) {
                    (PowerPointParagraphDrawing head, rest) = Divide(rest, fitting);
                    Add(head, 0D);
                }
                column++;
                y = 0D;
            }
            Add(rest, unused);
            y += rest.SpaceAfter;
            flowHeight = Math.Max(flowHeight, y - unused);
        }
        return new PowerPointTextFlow(placed, flowHeight, paintedBottom);

        void Add(PowerPointParagraphDrawing part, double unused) {
            placed.Add((part, columns.Left(column), y));
            // Full leading advances the next paragraph; its unused trailing
            // area does not make the last visible glyph exceed the frame.
            if (part.HasContent) paintedBottom = Math.Max(paintedBottom, y + part.PaintedHeight);
            y += part.Height;
            flowHeight = Math.Max(flowHeight, y - unused);
        }
    }

    /// <summary>Divides a paragraph after some of its lines. The second part has no list marker and no first-line indent.</summary>
    private static (PowerPointParagraphDrawing Head, PowerPointParagraphDrawing Tail) Divide(PowerPointParagraphDrawing paragraph, int lines) {
        int end = paragraph.Lines[lines - 1].SourceTextEnd, length = paragraph.RichRuns.Sum(run => run.Text.Length);
        double leading = paragraph.PaintedHeight - paragraph.Height;
        var indent = new OfficeTextParagraphIndent(paragraph.Indent.ContinuationLineOffset, paragraph.Indent.ContinuationLineOffset);
        List<OfficeRichTextLine> first = paragraph.Lines.Take(lines).ToList();
        // The tail is measured from its own start.
        List<OfficeRichTextLine> second = paragraph.Lines.Skip(lines).Select(line => {
            OfficeRichTextLine copy = line.WithPlacement(line.Segments, line.LineHeight, line.OffsetX);
            copy.SourceTextEnd = line.SourceTextEnd - end;
            return copy;
        }).ToList();
        List<OfficeRichTextRun> head = SliceRuns(paragraph.RichRuns, 0, end, dropsBreak: true);
        // The hyphen of a soft hyphen shows only where a line ends inside the text, so it is written out at the end of a column.
        if (head.Count > 0 && paragraph.SoftHyphens?.Breaks(end - 1, end + 1).Any() == true) {
            OfficeRichTextRun last = head[head.Count - 1];
            head[head.Count - 1] = CopyRun(last, last.Text + "-", last.FontSizePoints, last.Color, keepsHighlight: true);
        }
        return (Part(head, first, paragraph.Indent, paragraph.Label, paragraph.SpaceBefore, 0D, continues: true, paragraph.SoftHyphens?.Slice(0, end)),
            Part(SliceRuns(paragraph.RichRuns, end, length - end, dropsBreak: false), second, indent, null, 0D, paragraph.SpaceAfter, paragraph.Continues, paragraph.SoftHyphens?.Slice(end, length - end)));

        PowerPointParagraphDrawing Part(List<OfficeRichTextRun> runs, List<OfficeRichTextLine> part, OfficeTextParagraphIndent partIndent,
            OfficeTextParagraphLabel? label, double before, double after, bool continues, OfficeRichTextHyphenation? softHyphens) {
            double height = part.Sum(line => line.LineHeight);
            return PowerPointParagraphDrawing.FromRichText(runs, paragraph.Alignment, partIndent, paragraph.LineHeight, height, height + leading,
                before, after, paragraph.MeasuredWidth, paragraph.Clipped, paragraph.LineSpacing, label, part, continues, softHyphens, paragraph.BaselineRatio, paragraph.WordBreaks);
        }
    }

    private static List<OfficeRichTextRun> SliceRuns(IReadOnlyList<OfficeRichTextRun> runs, int start, int length, bool dropsBreak) {
        var slice = new List<OfficeRichTextRun>();
        int position = 0;
        foreach (OfficeRichTextRun run in runs) {
            int from = Math.Max(0, start - position), to = Math.Min(run.Text.Length, start + length - position);
            if (to > from) slice.Add(CopyRun(run, run.Text.Substring(from, to - from), run.FontSizePoints, run.Color, keepsHighlight: true));
            position += run.Text.Length;
        }
        // A line break that ends a column would otherwise start one more line there.
        if (dropsBreak && slice.Count > 0) {
            OfficeRichTextRun last = slice[slice.Count - 1];
            int kept = last.Text.EndsWith("\r\n", StringComparison.Ordinal) ? last.Text.Length - 2
                : last.Text.EndsWith("\n", StringComparison.Ordinal) ? last.Text.Length - 1 : last.Text.Length;
            slice[slice.Count - 1] = CopyRun(last, last.Text.Substring(0, kept), last.FontSizePoints, last.Color, keepsHighlight: true);
        }
        return slice;
    }

    private static OfficeRichTextRun CopyRun(OfficeRichTextRun run, string text, double size, OfficeColor color, bool keepsHighlight) =>
        new(size, text, color, run.Bold, run.Italic, run.Underline, run.FontFamily, run.Strikethrough, keepsHighlight ? run.BackgroundColor : null,
            run.UnderlineStyle, run.StrikethroughStyle, run.Baseline, run.ParagraphIndent) {
            AutomaticPairKerningThreshold = run.AutomaticPairKerningThreshold, LanguageId = run.LanguageId, LinkUri = run.LinkUri,
            LinkDestinationName = run.LinkDestinationName, DecorationColor = run.DecorationColor, Paint = run.Paint
        };

    private static bool TextBoxFlowFits(IReadOnlyList<PowerPointParagraphDrawing> paragraphs, PowerPointTextColumns columns, double height) {
        if (paragraphs.Any(paragraph => paragraph.Clipped || paragraph.MeasuredWidth > columns.Width + 0.001D)) return false;
        PowerPointTextFlow flow = PlaceParagraphs(paragraphs, columns, height);
        return flow.Height <= height + 0.001D && flow.PaintedBottom <= height + 0.001D;
    }

    private readonly struct PowerPointTextColumns {
        internal PowerPointTextColumns(int count, double width, double gap, bool rightToLeft = false) =>
            (Count, Width, Gap, RightToLeft) = (count, width, gap, rightToLeft);

        internal int Count { get; }

        internal double Width { get; }

        internal double Gap { get; }

        /// <summary>The first column is the one on the right.</summary>
        internal bool RightToLeft { get; }

        internal double Left(int column) => (RightToLeft ? Count - 1 - column : column) * (Width + Gap);
    }

    private sealed class PowerPointTextFlow {
        internal PowerPointTextFlow(IReadOnlyList<(PowerPointParagraphDrawing Paragraph, double X, double Y)> paragraphs, double height, double paintedBottom) =>
            (Paragraphs, Height, PaintedBottom) = (paragraphs, height, paintedBottom);

        internal IReadOnlyList<(PowerPointParagraphDrawing Paragraph, double X, double Y)> Paragraphs { get; }

        /// <summary>The height of the tallest column with the spacing that belongs to it.</summary>
        internal double Height { get; }

        internal double PaintedBottom { get; }
    }
}
