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
        double limit = options.WorksheetRunningLine != null ? lineWidth : Math.Max(room - taken, lineWidth);
        if (MeasurePageTextRuns(runs, font, fontSize, options) <= limit) return runs;

        var wrapped = new List<PdfTextRun>();
        // An empty line has the font size of the break that ends it.
        var separators = new List<PdfTextRun>();
        int index = 0;
        foreach (IReadOnlyList<PdfTextRun> line in BuildPageTextLineRuns(runs, separators: separators)) {
            if (index > 0) wrapped.Add(LineBreak(separators[index - 1]));
            index++;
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
        if (options.WorksheetRunningLine != null) {
            // The caller placed the first header line and the last footer line as they were before they wrapped.
            List<(double Above, double Below)> source = MeasureWorksheetLines(authored, fontSize, options), lines = MeasureWorksheetLines(wrapped, fontSize, options);
            if (isHeader) return baseline + source[0].Above - lines[0].Above;
            baseline += lines[lines.Count - 1].Below - source[source.Count - 1].Below;
            for (int index = 1; index < lines.Count; index++) baseline += lines[index - 1].Below + lines[index].Above;
            return baseline;
        }
        double height = LinesHeight(wrapped);
        if (height <= 0D) return baseline;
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

    /// <summary>The room of each line of worksheet header or footer text. A line without visible text is as high as its formatting.</summary>
    private static List<(double Above, double Below)> MeasureWorksheetLines(IReadOnlyList<PdfTextRun> runs, double defaultFontSize, PdfCreateOptions options) {
        var lines = new List<(double Above, double Below)> { default };
        bool visible = false;
        foreach (PdfTextRun run in runs) {
            (double above, double below) = options.WorksheetRunningLine!(run.FontFamily, run.FontSize?.ToPoints() ?? defaultFontSize);
            string text = run.InlineElement == null ? run.Text ?? string.Empty : string.Empty;
            bool partVisible = run.InlineElement != null;
            for (int index = 0; index <= text.Length; index++) {
                bool ends = index == text.Length;
                if (!ends && text[index] is not ('\r' or '\n' or WrappedPageTextLine)) {
                    partVisible |= !char.IsWhiteSpace(text[index]);
                    continue;
                }
                (double Above, double Below) line = partVisible && !visible ? default : lines[lines.Count - 1];
                if (partVisible || !visible) lines[lines.Count - 1] = (Math.Max(line.Above, above), Math.Max(line.Below, below));
                visible |= partVisible;
                if (ends) break;
                if (text[index] == '\r' && index + 1 < text.Length && text[index + 1] == '\n') index++;
                lines.Add(default);
                visible = partVisible = false;
            }
        }
        return lines;
    }
}
