using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> BuildPageTextRuns(string text, PdfStandardFont font, double fontSize, global::OfficeIMO.OfficeColor? color, PdfCreateOptions opts, string? fontFamily = null) {
        (bool bold, bool italic) = GetPageTextFontStyle(font);
        var run = new PdfTextRun(
            text,
            bold: bold,
            underline: false,
            color: color,
            italic: italic,
            strikethrough: false,
            fontSize: global::OfficeIMO.OfficeLength.Points(fontSize),
            standardFont: ChooseNormal(font),
            fontFamily: fontFamily);
        return NormalizeFallbackRuns(new[] { run }, ChooseNormal(font), opts);
    }

    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> BuildPageTextRunsFromSegments(
        System.Collections.Generic.IReadOnlyList<PdfFooterSegment> segments,
        int page,
        int pages,
        int documentPages,
        PdfStandardFont font,
        double fontSize,
        global::OfficeIMO.OfficeColor? color,
        PdfCreateOptions opts,
        string? fontFamily) {
        (bool bold, bool italic) = GetPageTextFontStyle(font);
        var runs = new System.Collections.Generic.List<PdfTextRun>(segments.Count);
        foreach (PdfFooterSegment segment in segments) {
            string text = segment.Kind switch {
                PdfFooterSegmentKind.Text => segment.Text ?? string.Empty,
                PdfFooterSegmentKind.PageNumber => opts.PageNumberInDashes && !segment.PageNumberStyle.HasValue
                    ? PdfPageNumberFormatter.FormatInDashes(page, opts.PageNumberStyle) : FormatPageNumber(page, segment.PageNumberStyle ?? opts.PageNumberStyle),
                PdfFooterSegmentKind.TotalPages => FormatPageNumber(pages, opts.PageNumberStyle),
                PdfFooterSegmentKind.DocumentPages => FormatPageNumber(documentPages, opts.PageNumberStyle),
                _ => throw new System.ArgumentOutOfRangeException(nameof(segments), segment.Kind, "PDF header/footer segment kind is not supported.")
            };

            if (segment.StyledRun != null) {
                runs.Add(CreateStyledTextRun(text, segment.StyledRun, segment.StyledRun.StandardFont, fontFamily));
            } else {
                runs.Add(new PdfTextRun(
                    text,
                    bold: bold,
                    underline: false,
                    color: color,
                    italic: italic,
                    strikethrough: false,
                    fontSize: global::OfficeIMO.OfficeLength.Points(fontSize),
                    standardFont: ChooseNormal(font),
                    fontFamily: fontFamily));
            }
        }

        return NormalizeFallbackRuns(runs, ChooseNormal(font), opts);
    }

    private static bool TryResolvePageTextNamedFont(PdfCreateOptions options, string? fontFamily, PdfStandardFont font, out PdfNamedFontFace namedFont) {
        (bool bold, bool italic) = GetPageTextFontStyle(font);
        return options.TryResolveNamedFontFace(fontFamily, bold, italic, out namedFont);
    }

    private static (bool Bold, bool Italic) GetPageTextFontStyle(PdfStandardFont font) {
        bool bold = font == PdfStandardFont.HelveticaBold ||
            font == PdfStandardFont.HelveticaBoldOblique ||
            font == PdfStandardFont.TimesBold ||
            font == PdfStandardFont.TimesBoldItalic ||
            font == PdfStandardFont.CourierBold ||
            font == PdfStandardFont.CourierBoldOblique;
        bool italic = font == PdfStandardFont.HelveticaOblique ||
            font == PdfStandardFont.HelveticaBoldOblique ||
            font == PdfStandardFont.TimesItalic ||
            font == PdfStandardFont.TimesBoldItalic ||
            font == PdfStandardFont.CourierOblique ||
            font == PdfStandardFont.CourierBoldOblique;
        return (bold, italic);
    }

    private static double MeasurePageTextRuns(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, PdfStandardFont baseFont, double fontSize, PdfCreateOptions opts) {
        double width = 0D;
        foreach (System.Collections.Generic.IReadOnlyList<PdfTextRun> line in BuildPageTextLineRuns(runs)) {
            width = Math.Max(width, MeasurePageTextLineRuns(line, BuildPageTextSegments(line, baseFont, fontSize, opts)));
        }

        return width;
    }

    private static double MeasurePageTextLineRuns(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, RichSeg[] segments) {
        double width = 0D;
        for (int index = 0; index < runs.Count; index++) {
            PdfTextRun run = runs[index];
            width += run.HorizontalOffset;
            width += GetRichSegmentWidth(segments[index]);
        }

        return width;
    }

    private static System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>> BuildPageTextLineRuns(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs, System.Collections.Generic.HashSet<int>? continued = null,
        System.Collections.Generic.List<PdfTextRun>? separators = null) {
        var lines = new System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>>();
        var current = new System.Collections.Generic.List<PdfTextRun>();
        lines.Add(current);

        foreach (PdfTextRun run in runs) {
            if (run.InlineElement != null) {
                current.Add(run);
                continue;
            }

            string text = run.Text ?? string.Empty;
            if (text.Length == 0) {
                continue;
            }

            int segmentStart = 0;
            for (int index = 0; index < text.Length; index++) {
                char ch = text[index];
                if (ch != '\r' && ch != '\n' && ch != WrappedPageTextLine) {
                    continue;
                }

                if (index > segmentStart) {
                    current.Add(CreateStyledTextRun(text.Substring(segmentStart, index - segmentStart), run, run.StandardFont));
                }

                if (lines.Count >= MaximumTextLayoutLines)
                    throw new System.IO.InvalidDataException("PDF page text layout exceeds the 100,000-line limit.");
                current = new System.Collections.Generic.List<PdfTextRun>();
                if (ch == WrappedPageTextLine) continued?.Add(lines.Count);
                lines.Add(current);
                separators?.Add(run);
                if (ch == '\r' && index + 1 < text.Length && text[index + 1] == '\n') {
                    index++;
                }

                segmentStart = index + 1;
            }

            if (segmentStart < text.Length) {
                current.Add(CreateStyledTextRun(text.Substring(segmentStart), run, run.StandardFont));
            }
        }

        return lines;
    }

    private static void AppendPageTextRuns(
        StringBuilder sb,
        System.Collections.Generic.IReadOnlyList<PdfTextRun> runs,
        PdfStandardFont baseFont,
        string baseFontResource,
        System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources,
        System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources,
        double fontSize,
        global::OfficeIMO.OfficeColor? color,
        double x,
        double y,
        PdfCreateOptions opts,
        double? lineBoxWidth = null,
        OfficeAlignment alignment = OfficeAlignment.Left) {
        var continued = new System.Collections.Generic.HashSet<int>();
        var lines = BuildPageTextLineRuns(runs, continued);
        double[] baselines = BuildPageTextLineBaselines(runs, lines, y, fontSize, opts);
        BidiParagraphLine?[] bidiLines = ResolvePageTextBidiLines(lines, continued);
        AppendPageTextRunDecorations(sb, lines, baselines, baseFont, fontSize, color, x, opts, lineBoxWidth, alignment, bidiLines);

        var content = new ContentStreamBuilder(sb)
            .BeginText()
            .Font(baseFontResource, fontSize, opts.NeedsSyntheticOblique(baseFont), syntheticBold: opts.NeedsSyntheticBold(baseFont))
            .FillColor(ResolvePageTextColor(color, opts))
            .TextLeading(fontSize * 1.2D);

        double currentTextRise = 0D;
        for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++) {
            System.Collections.Generic.IReadOnlyList<PdfTextRun> line = lines[lineIndex];
            double dx = 0D;
            RichSeg[] segments = BuildPageTextSegments(line, baseFont, fontSize, opts);
            BidiLineLayout? bidiLine = LayoutPageTextBidiLine(segments, bidiLines[lineIndex], opts);
            if (lineBoxWidth.HasValue) {
                double lineWidth = MeasurePageTextLineRuns(line, segments) + (bidiLine?.WidthAdjustment ?? 0D);
                if (alignment == OfficeAlignment.Center) {
                    dx = Math.Max(0D, (lineBoxWidth.Value - lineWidth) / 2D);
                } else if (alignment == OfficeAlignment.Right) {
                    dx = Math.Max(0D, lineBoxWidth.Value - lineWidth);
                }
            }
            if (lineIndex > 0 && Math.Abs(currentTextRise) > 0.0001D) {
                content.TextRise(0D);
                currentTextRise = 0D;
            }
            double cursorX = x + dx;
            for (int runIndex = 0; runIndex < line.Count; runIndex++) {
                PdfTextRun run = line[runIndex];
                RichSeg segment = segments[runIndex];
                string text = run.Text ?? string.Empty;
                if (text.Length == 0) {
                    continue;
                }

                if (bidiLine != null) cursorX = x + dx + bidiLine.VisualX[runIndex];
                else cursorX += run.HorizontalOffset;

                PdfStandardFont runFont = ResolvePageTextRunFont(run, baseFont);
                PdfNamedFontFace? namedFont = opts.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace resolvedNamedFont)
                    ? resolvedNamedFont
                    : null;
                string fontResource = ResolvePageTextFontResource(fontResources, namedFontResources, runFont, namedFont);
                double requestedFontSize = (run.FontSize?.ToPoints()) ?? fontSize;
                double runFontSize = EffectiveRichFontSize(requestedFontSize, run.Baseline);
                double textRise = TextRiseForBaseline(requestedFontSize, run.Baseline) + run.BaselineShift;
                content.Font(fontResource, runFontSize, opts.NeedsSyntheticOblique(runFont, namedFont), syntheticBold: opts.NeedsSyntheticBold(runFont, namedFont));
                if (Math.Abs(textRise - currentTextRise) > 0.0001D) {
                    content.TextRise(textRise);
                    currentTextRise = textRise;
                }
                ApplyRichTextSpacing(content, run.HorizontalTextScaling, (run.CharacterSpacing.ToPoints()));
                content
                    .TextMatrix(cursorX, baselines[lineIndex])
                    .FillColor(ResolvePageTextColor(run.Color ?? color, opts))
                    .ShowText((bidiLine?.Commands?[runIndex] ?? segment.KerningCommand ?? EncodeTextShowCommand(text, runFont, namedFont, opts, run.FeatureSettings, run.TextDirection)).WithSourceText(run.SourceText), runFontSize, textRise);
                ResetRichTextSpacing(content, run.HorizontalTextScaling, (run.CharacterSpacing.ToPoints()));
                cursorX += GetRichSegmentWidth(segment);
            }
        }

        if (Math.Abs(currentTextRise) > 0.0001D) {
            content.TextRise(0D);
        }

        content.EndText();
    }

    /// <summary>
    /// Resolves the directions of each paragraph with right-to-left letters, whose first strong letter decides where it starts, and
    /// splits the runs of its lines where the direction changes, so that each can take its own place. Lines without an entry stay as they are.
    /// </summary>
    private static BidiParagraphLine?[] ResolvePageTextBidiLines(
        System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>> lines, System.Collections.Generic.HashSet<int> continued) {
        var result = new BidiParagraphLine?[lines.Count];
        for (int start = 0, end; start < lines.Count; start = end) {
            for (end = start + 1; continued.Contains(end);) end++;
            if (!lines.GetRange(start, end - start).Any(static line => line.Any(static run => OfficeUnicodeBidi.ContainsRightToLeft(run.Text)))) continue;

            var text = new StringBuilder();
            var starts = new int[end - start];
            for (int index = start; index < end; index++) {
                // The space that a wrapped line lost.
                if (index > start) text.Append(' ');
                starts[index - start] = text.Length;
                foreach (PdfTextRun run in lines[index]) text.Append(PageTextOf(run));
            }
            int[] scalars = OfficeUnicodeBidi.ToScalars(text.ToString(), out int[] positions);
            OfficeUnicodeBidi.Paragraph paragraph = OfficeUnicodeBidi.Resolve(scalars, paragraphLevel: null);
            int scalar = 0;
            for (int index = start; index < end; index++) {
                while (scalar < scalars.Length && positions[scalar] < starts[index - start]) scalar++;
                int first = scalar, last = starts[index - start] + lines[index].Sum(static run => PageTextOf(run).Length);
                while (scalar < scalars.Length && positions[scalar] < last) scalar++;
                byte[] levels = paragraph.GetLineLevels(first, scalar);
                result[index] = new BidiParagraphLine(paragraph.ParagraphLevel, levels);
                lines[index] = SplitPageTextBidiRuns(lines[index], levels, positions, first, starts[index - start]);
            }
        }
        return result;
    }

    private static string PageTextOf(PdfTextRun run) => run.InlineElement != null ? "\uFFFC" : run.Text ?? string.Empty;

    private static System.Collections.Generic.List<PdfTextRun> SplitPageTextBidiRuns(
        System.Collections.Generic.IReadOnlyList<PdfTextRun> line, byte[] levels, int[] positions, int firstScalar, int offset) {
        var result = new System.Collections.Generic.List<PdfTextRun>();
        int scalar = 0;
        foreach (PdfTextRun run in line) {
            int start = 0, length = PageTextOf(run).Length, first = scalar;
            for (; scalar < levels.Length && positions[firstScalar + scalar] < offset + length; scalar++) {
                if (scalar == first || levels[scalar] == levels[scalar - 1]) continue;
                int position = positions[firstScalar + scalar] - offset;
                result.Add(SlicePageTextRun(run, start, position));
                start = position;
            }
            result.Add(run.InlineElement != null ? run : SlicePageTextRun(run, start, length));
            offset += length;
        }
        return result;
    }

    private static BidiLineLayout? LayoutPageTextBidiLine(RichSeg[] segments, BidiParagraphLine? line, PdfCreateOptions options) =>
        line == null ? null : CreateBidiLineLayout(segments.ToList(), line, 0D, authoredDirection: false, options, reorderTabs: false);

    private static PdfStandardFont ResolvePageTextRunFont(PdfTextRun run, PdfStandardFont baseFont) {
        PdfStandardFont runBaseFont = run.StandardFont ?? baseFont;
        return (run.Bold && run.Italic)
            ? ChooseBoldItalic(ChooseNormal(runBaseFont))
            : run.Bold
                ? ChooseBold(ChooseNormal(runBaseFont))
                : run.Italic
                    ? ChooseItalic(ChooseNormal(runBaseFont))
                    : runBaseFont;
    }

    private static string ResolvePageTextFontResource(System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources, PdfStandardFont font) {
        if (!fontResources.TryGetValue(font, out string? fontResource)) {
            throw new InvalidOperationException("PDF page text font resource was not registered before rendering.");
        }

        return fontResource;
    }

    private static string ResolvePageTextFontResource(
        System.Collections.Generic.IReadOnlyDictionary<PdfStandardFont, string> fontResources,
        System.Collections.Generic.IReadOnlyDictionary<PdfNamedFontFace, string> namedFontResources,
        PdfStandardFont font,
        PdfNamedFontFace? namedFont) {
        if (namedFont.HasValue && namedFontResources.TryGetValue(namedFont.Value, out string? namedFontResource)) {
            return namedFontResource;
        }

        return ResolvePageTextFontResource(fontResources, font);
    }

    private static void AppendPageText(StringBuilder sb, string text, PdfStandardFont font, string fontResource, double fontSize, global::OfficeIMO.OfficeColor? color, double x, double y, PdfCreateOptions opts) {
        var content = new ContentStreamBuilder(sb)
            .BeginText()
            .Font(fontResource, fontSize, opts.NeedsSyntheticOblique(font), syntheticBold: opts.NeedsSyntheticBold(font))
            .FillColor(ResolvePageTextColor(color, opts));

        content
            .TextMatrix(x, y)
            .ShowText(EncodeTextShowCommand(text, font, opts), fontSize)
            .EndText();
    }

    private static global::OfficeIMO.OfficeColor ResolvePageTextColor(global::OfficeIMO.OfficeColor? color, PdfCreateOptions opts) =>
        color ?? opts.DefaultTextColor ?? global::OfficeIMO.OfficeColor.Black;

    private static string FormatPageText(string format, int page, int pages, int documentPages, PdfPageNumberStyle style) {
        string pageText = FormatPageNumber(page, style);
        string pagesText = FormatPageNumber(pages, style);
        string documentPagesText = FormatPageNumber(documentPages, style);
        return format
            .Replace("{page}", pageText)
            .Replace("{pages}", pagesText)
            .Replace("{documentpages}", documentPagesText);
    }

    private static string FormatPageNumber(int number, PdfPageNumberStyle style) {
        return PdfPageNumberFormatter.Format(number, style);
    }

}
