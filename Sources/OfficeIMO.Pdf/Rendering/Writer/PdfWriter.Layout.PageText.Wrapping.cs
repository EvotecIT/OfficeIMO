using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Wraps header or footer text that would run off the page. The lines end at the margins, or where the pictures and
    /// shapes of the same zone leave room. Text that fits the page keeps its lines, also when it passes the margin.
    /// </summary>
    private static IReadOnlyList<PdfTextRun> WrapPageText(IReadOnlyList<PdfTextRun> runs, PdfCreateOptions options, OfficeAlignment alignment,
        int variantPage, PdfStandardFont font, double fontSize, bool isHeader) {
        double left = options.MarginLeft.ToPoints(), right = options.MarginRight.ToPoints(), page = options.PageWidth.ToPoints();
        double room = page - (alignment == OfficeAlignment.Center ? Math.Abs(left - right) : alignment == OfficeAlignment.Right ? right : left);
        double objects = CombineHeaderFooterInlineWidths(
            MeasureHeaderFooterImagesWidth(isHeader ? options.GetHeaderImagesForPage(variantPage) : options.GetFooterImagesForPage(variantPage), alignment),
            MeasureHeaderFooterShapesWidth(isHeader ? options.GetHeaderShapesForPage(variantPage) : options.GetFooterShapesForPage(variantPage), alignment));
        double content = page - left - right, taken = objects > 0D ? objects + HeaderFooterInlineGap : 0D;
        // Beside wide objects the text may pass the margin rather than wrap to a sliver.
        double lineWidth = content - taken >= content / 2D ? content - taken : Math.Max(room - taken, fontSize * 4D);
        double limit = options.WrapsRunningTextAtMargins ? lineWidth : Math.Max(room - taken, lineWidth);
        if (MeasurePageTextRuns(runs, font, fontSize, options) <= limit) return runs;

        var wrapped = new List<PdfTextRun>();
        bool first = true;
        foreach (IReadOnlyList<PdfTextRun> line in BuildPageTextLineRuns(runs)) {
            if (!first) wrapped.Add(LineBreak(wrapped.Count > 0 ? wrapped[wrapped.Count - 1] : runs[0]));
            first = false;
            if (MeasurePageTextLineRuns(line, BuildPageTextSegments(line, font, fontSize, options)) <= limit) wrapped.AddRange(line);
            else WrapPageTextLine(line, lineWidth, run => MeasurePageTextLineRuns(new[] { run }, BuildPageTextSegments(new[] { run }, font, fontSize, options)), wrapped);
        }
        return wrapped;
    }

    // A line separator starts a new line of the same paragraph, so the lines keep one direction.
    private const char WrappedPageTextLine = '\u2028';

    private static PdfTextRun LineBreak(PdfTextRun style, char separator = '\n') =>
        CreateStyledTextRun(separator.ToString(), style, style.StandardFont).WithHorizontalOffset(0D);

    private static PdfTextRun SlicePageTextRun(PdfTextRun run, int start, int end) {
        if (start == 0 && end == (run.Text?.Length ?? 0) || end == 0) return run;
        PdfTextRun part = CreateStyledTextRun(run.Text!.Substring(start, end - start), run, run.StandardFont);
        return start == 0 ? part : part.WithHorizontalOffset(0D);
    }

    private static void WrapPageTextLine(IReadOnlyList<PdfTextRun> line, double lineWidth, Func<PdfTextRun, double> measure, List<PdfTextRun> output) {
        // A word can change its style or font inside, so it is a list of pieces.
        var word = new List<(PdfTextRun Run, int Start, int End, double Width)>();
        var spaces = new List<(PdfTextRun Run, int Start, int End, double Width)>();
        // The pieces of one run stay one run on a line, so that right-to-left text and ligatures keep their form.
        PdfTextRun? open = null;
        int openStart = 0, openEnd = 0;
        double used = 0D;
        foreach (PdfTextRun run in line) {
            string text = run.InlineElement == null ? run.Text ?? string.Empty : string.Empty;
            if (text.Length == 0) {
                word.Add((run, 0, 0, measure(run)));
                continue;
            }
            for (int start = 0; start < text.Length;) {
                bool space = IsBreakingSpace(text[start]);
                int end = start + 1;
                while (end < text.Length && IsBreakingSpace(text[end]) == space) end++;
                if (space) AddWord();
                (space ? spaces : word).Add((run, start, end, measure(SlicePageTextRun(run, start, end))));
                start = end;
            }
        }
        AddWord();
        Close();

        void AddWord() {
            if (word.Count == 0) return;
            double wordWidth = word.Sum(piece => piece.Width);
            if (used > 0D && used + spaces.Sum(piece => piece.Width) + wordWidth > lineWidth) Break();
            foreach (var piece in spaces) Append(piece.Run, piece.Start, piece.End, piece.Width);
            spaces.Clear();
            foreach (var piece in word) {
                if (wordWidth <= lineWidth || piece.End == 0) Append(piece.Run, piece.Start, piece.End, piece.Width);
                else AddCharacters(piece.Run, piece.Start, piece.End);
            }
            word.Clear();
        }

        void AddCharacters(PdfTextRun run, int start, int end) {
            foreach (string element in OfficeTextElements.Enumerate(run.Text.Substring(start, end - start))) {
                double width = measure(SlicePageTextRun(run, start, start + element.Length));
                if (used > 0D && used + width > lineWidth) Break();
                Append(run, start, start + element.Length, width);
                start += element.Length;
            }
        }

        void Append(PdfTextRun run, int start, int end, double width) {
            used += width;
            if (ReferenceEquals(open, run) && openEnd == start) {
                openEnd = end;
                return;
            }
            Close();
            open = run;
            openStart = start;
            openEnd = end;
        }

        void Close() {
            if (open != null) output.Add(SlicePageTextRun(open, openStart, openEnd));
            open = null;
        }

        void Break() {
            Close();
            output.Add(LineBreak(line[0], WrappedPageTextLine));
            spaces.Clear();
            used = 0D;
        }

        static bool IsBreakingSpace(char value) => char.IsWhiteSpace(value) && value != '\u00A0' && value != '\u202F';
    }

    /// <summary>
    /// The baseline of the first line. Lines that wrapping added move a header up, away from the page's content, as far as the
    /// page allows. A footer moves up when its lines would run off the bottom. Worksheets keep the first header line and the
    /// last footer line in place instead, as Excel does.
    /// </summary>
    private static double PlacePageText(IReadOnlyList<PdfTextRun> authored, IReadOnlyList<PdfTextRun> wrapped, PdfCreateOptions options,
        PdfStandardFont font, double fontSize, bool isHeader) {
        double baseline = isHeader
            ? options.PageHeight.ToPoints() - options.MarginTop.ToPoints() + options.HeaderOffsetY.ToPoints()
            : options.MarginBottom.ToPoints() - options.FooterOffsetY.ToPoints();
        double height = LinesHeight(wrapped);
        if (height <= 0D) return baseline;
        if (options.WrapsRunningTextAtMargins) return isHeader ? baseline : baseline + height;
        if (isHeader && ReferenceEquals(authored, wrapped)
            || !TryGetPageTextVerticalBounds(wrapped, font, fontSize, options, baseline, out double bottom, out double top)) return baseline;
        return baseline + (isHeader
            ? Math.Min(height - LinesHeight(authored), Math.Max(0D, options.PageHeight.ToPoints() - top))
            : Math.Min(height, Math.Max(0D, -bottom)));

        double LinesHeight(IReadOnlyList<PdfTextRun> runs) {
            var lines = BuildPageTextLineRuns(runs);
            return lines.Take(lines.Count - 1).Sum(line => GetPageTextLineLeading(line, fontSize));
        }
    }
}
