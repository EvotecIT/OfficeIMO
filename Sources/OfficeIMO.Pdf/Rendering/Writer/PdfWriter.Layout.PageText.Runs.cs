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

    private static System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTextRun>> BuildPageTextLineRuns(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs) {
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
                if (ch != '\r' && ch != '\n') {
                    continue;
                }

                if (index > segmentStart) {
                    current.Add(CreateStyledTextRun(text.Substring(segmentStart, index - segmentStart), run, run.StandardFont));
                }

                if (lines.Count >= MaximumTextLayoutLines)
                    throw new System.IO.InvalidDataException("PDF page text layout exceeds the 100,000-line limit.");
                current = new System.Collections.Generic.List<PdfTextRun>();
                lines.Add(current);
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
        var lines = BuildPageTextLineRuns(runs);
        double[] baselines = BuildPageTextLineBaselines(lines, y, fontSize, opts);
        int? bidiLevel = ResolvePageTextBidiLevel(runs);
        if (bidiLevel.HasValue) lines = lines.ConvertAll(line => SplitPageTextBidiRuns(line, bidiLevel.Value));
        AppendPageTextRunDecorations(sb, lines, baselines, baseFont, fontSize, color, x, opts, lineBoxWidth, alignment, bidiLevel);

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
            if (lineBoxWidth.HasValue) {
                double lineWidth = MeasurePageTextLineRuns(line, segments);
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
            BidiLineLayout? bidiLine = LayoutPageTextBidiLine(segments, bidiLevel, opts);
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

    /// <summary>The direction of header or footer text with right-to-left letters, from its first strong letter; null without such letters.</summary>
    private static int? ResolvePageTextBidiLevel(System.Collections.Generic.IReadOnlyList<PdfTextRun> runs) =>
        runs.Any(static run => run.InlineElement == null && OfficeUnicodeBidi.ContainsRightToLeft(run.Text)) ? ResolveRightToLeftParagraph(runs) ? 1 : 0 : null;

    /// <summary>Splits the runs of a line where the direction changes, so that each can take its own place on the line.</summary>
    private static System.Collections.Generic.IReadOnlyList<PdfTextRun> SplitPageTextBidiRuns(System.Collections.Generic.IReadOnlyList<PdfTextRun> line, int level) {
        if (line.Any(static run => run.InlineElement != null)) return line;
        int[] scalars = OfficeUnicodeBidi.ToScalars(string.Concat(line.Select(static run => run.Text)), out int[] starts);
        byte[] levels = OfficeUnicodeBidi.Resolve(scalars, level).GetLineLevels(0, scalars.Length);
        var result = new System.Collections.Generic.List<PdfTextRun>();
        int offset = 0, scalar = 0;
        foreach (PdfTextRun run in line) {
            int start = 0, end = offset + run.Text.Length, first = scalar;
            for (; scalar < scalars.Length && starts[scalar] < end; scalar++) {
                if (scalar == first || levels[scalar] == levels[scalar - 1]) continue;
                result.Add(SlicePageTextRun(run, start, starts[scalar] - offset));
                start = starts[scalar] - offset;
            }
            result.Add(SlicePageTextRun(run, start, run.Text.Length));
            offset = end;
        }
        return result;
    }

    private static BidiLineLayout? LayoutPageTextBidiLine(RichSeg[] segments, int? level, PdfCreateOptions options) => level.HasValue
        ? CreateBidiLineLayout(segments.ToList(), new BidiParagraphLine(level.Value), 0D, authoredDirection: false, options, reorderTabs: false) : null;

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
