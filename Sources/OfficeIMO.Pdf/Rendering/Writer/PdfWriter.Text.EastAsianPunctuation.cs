using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>What an imported line of East Asian text may do with its punctuation marks to end one character later.</summary>
[Flags]
internal enum PdfPunctuationFit {
    None = 0,
    /// <summary>A closing mark that ends the line can stand past its edge.</summary>
    Hangs = 1,
    /// <summary>Each mark can give up half of its width.</summary>
    Compresses = 2,
    /// <summary>Lines of any alignment do so, not only justified ones.</summary>
    AnyAlignment = 4,
    /// <summary>The space that separates East Asian from Latin text can give up half of its width.</summary>
    Gaps = 8,
    /// <summary>A space can shrink to half of the average character width of its font, and justified text widens it up to the whole of it.</summary>
    Spaces = 16,
    /// <summary>With <see cref="Spaces"/>, a space keeps a quarter of the character size instead.</summary>
    BalancedSpaces = 32,
    /// <summary>Symbols that East Asian and other text share take the East Asian font.</summary>
    EastAsianSymbols = 64,
    /// <summary>A space is as wide as half of the character size, whatever the font's own space is.</summary>
    WideSpaces = 128,
    /// <summary>The run's last character carries the space that separates East Asian from Latin text.</summary>
    EndsWithGap = 256,
    /// <summary>The run is one mark that gives up half of its width to the mark after it, unless the line ends between the two.</summary>
    Narrowed = 512,
    /// <summary>With <see cref="WideSpaces"/>, a space is as wide as the average character of its font instead.</summary>
    AverageSpaces = 1024
}

/// <summary>Which pairs of adjacent full-width marks close up in kerned text. The language of the text decides, not its font.</summary>
internal enum PdfMarkPairs {
    None = 0,
    /// <summary>Two closing or two opening brackets, and a closing one before an opening one.</summary>
    Brackets,
    Japanese,
    SimplifiedChinese,
    TraditionalChinese
}

internal static partial class PdfWriter {
    private const string OpeningMarks = "\u2018\u201C\u3008\u300A\u300C\u300E\u3010\u3014\uFF08";
    private const string PauseAndClosingMarks = "\u00B7\u2019\u201D\u3001\u3002\u3009\u300B\u300D\u300F\u3011\u3015\uFF01\uFF09\uFF0C\uFF1A\uFF1B";

    /// <summary>A mark whose glyph fills half of its square, which leaves the other half to give up.</summary>
    private static bool IsCompressibleMark(char value) => OpeningMarks.Contains(value) || PauseAndClosingMarks.Contains(value);

    /// <summary>A mark that no line starts with and that can stand past the end of one.</summary>
    private static bool IsHangingMark(char value) => value != '\u00B7' && PauseAndClosingMarks.Contains(value) || value is '\uFF1F' or '\uFF05';

    /// <summary>What the text already on a line adds to weighing its marks: the width it can give up and the width it takes on readily.</summary>
    private readonly record struct PunctuationRoom(double Compression, double Expansion, bool EndsWithCharacter = false);

    private static double MarkCompression(RichSeg segment) => EffectiveRichFontSize(segment.FontSize, segment.Baseline) / 2D;

    /// <summary>The marks of a text that can give up width. An opening mark takes it from the room after the character before it.</summary>
    private static int CountCompressibleMarks(string text, bool followsCharacter) =>
        text.Count(IsCompressibleMark) - (!followsCharacter && text.Length > 0 && OpeningMarks.Contains(text[0]) ? 1 : 0);

    /// <summary>An opening mark that closed up with the one after it: it keeps the room before it and leaves none between the two.</summary>
    private static bool IsClosedUpOpeningMark(RichSeg segment) => Permits(segment, PdfPunctuationFit.Narrowed) && OpeningMarks.Contains(segment.Text[0]);

    /// <summary>Whether the segments before an index end with a character that leaves room for an opening mark, and not with a space, a tab or an object.</summary>
    private static bool EndsWithCharacter(IReadOnlyList<RichSeg> line, int end) {
        for (int index = end - 1; index >= 0; index--) {
            if (line[index].InlineElement != null) return false;
            if (line[index].Text.Length > 0) return !IsClosedUpOpeningMark(line[index]);
            if (line[index].LeadingSpace) return false;
        }
        return false;
    }

    private static double MarkCompression(IReadOnlyList<RichSeg> line, int index) => Permits(line[index], PdfPunctuationFit.Narrowed) && !IsClosedUpOpeningMark(line[index]) ? 0D :
        CountCompressibleMarks(line[index].Text, !line[index].LeadingSpace && EndsWithCharacter(line, index)) * MarkCompression(line[index]);

    /// <summary>Whether a segment ends with the space Word adds where East Asian and Latin text meet.</summary>
    private static bool EndsWithAutomaticGap(RichSeg segment, char next) => EndsWithAutomaticGap(segment, next, segment.LineBreakRules?.Punctuation ?? PdfPunctuationFit.None);

    private static bool EndsWithAutomaticGap(RichSeg segment, char next, PdfPunctuationFit rules) => segment.InlineElement == null && segment.Text.Length > 0 &&
        rules.HasFlag(PdfPunctuationFit.EndsWithGap) && MeetsOtherScript(LastCharacter(segment.Text), next);

    // The quarter of the character size that separates the two is part of the segment's own character spacing.
    private static bool EndsWithAutomaticGap(RichSeg segment, char character, char next) => Permits(segment, PdfPunctuationFit.EndsWithGap) && MeetsOtherScript(character, next);

    private static bool MeetsOtherScript(char character, char next) =>
        IsEastAsianText(character) != IsEastAsianText(next) && IsSpacedCharacter(character) && IsSpacedCharacter(next);

    // A supplementary ideograph is known by its first surrogate.
    private static char LastCharacter(string text) => text[text.Length - (text.Length > 1 && char.IsLowSurrogate(text[text.Length - 1]) ? 2 : 1)];

    private static bool IsSpacedCharacter(char value) => char.IsLetterOrDigit(value) || value >= '\uD840' && value <= '\uD8BF';

    private static double AutomaticGap(RichSeg segment) => EffectiveRichFontSize(segment.FontSize, segment.Baseline) * .25D;

    private static char FirstCharacter(IReadOnlyList<RichSeg> line, int index) =>
        index < line.Count && line[index].InlineElement == null && !line[index].LeadingSpace && line[index].Text.Length > 0 ? line[index].Text[0] : ' ';

    private static bool Permits(RichSeg segment, PdfPunctuationFit fit) => segment.LineBreakRules?.Punctuation.HasFlag(fit) == true;

    // The space where two runs meet gives way when either of them is East Asian text that lets it.
    private static bool PermitsGap(IReadOnlyList<RichSeg> line, int index) => Permits(line[index], PdfPunctuationFit.Gaps) ||
        index + 1 < line.Count && Permits(line[index + 1], PdfPunctuationFit.Gaps);

    /// <summary>
    /// Measures the text on a line before the current run's next text. The segments from <paramref name="runStart"/> are the
    /// run's own and follow its rules, which they do not carry yet.
    /// </summary>
    private static PunctuationRoom MeasurePunctuationRoom(IReadOnlyList<RichSeg> line, string following, int runStart, PdfPunctuationFit run,
        PdfPunctuationFit punctuation, bool compressesSpaces, PdfCreateOptions options) {
        double compression = 0D, expansion = 0D;
        for (int index = WordCompressionStart(line); index < line.Count; index++) {
            RichSeg segment = line[index];
            if (compressesSpaces) compression += WordCompressionCapacity(segment, options);
            expansion += WordPreferredExpansionCapacity(segment);
            if (segment.InlineElement != null || segment.Text.Length == 0) continue;
            if ((index + 1 >= runStart && punctuation.HasFlag(PdfPunctuationFit.Gaps) || PermitsGap(line, index)) &&
                EndsWithAutomaticGap(segment, index + 1 < line.Count ? FirstCharacter(line, index + 1) : following[0],
                    index >= runStart ? run : segment.LineBreakRules?.Punctuation ?? PdfPunctuationFit.None)) {
                compression += AutomaticGap(segment) / 2D;
                expansion += AutomaticGap(segment);
            }
            if (index >= runStart ? run.HasFlag(PdfPunctuationFit.Compresses) : Permits(segment, PdfPunctuationFit.Compresses))
                compression += MarkCompression(line, index);
            expansion += segment.Text.Length * (GetWordPreferredCharacterCapacity(segment, options) ?? 0D);
        }
        return new PunctuationRoom(compression, expansion);
    }

    /// <summary>
    /// The room a line needs to end after the text. Compressed marks take the last characters when that changes the line less,
    /// in proportion to what it can give up, than stretching it from the break before does. The Word 2010 and earlier layouts
    /// compare the two changes themselves.
    /// </summary>
    private static double MeasurePunctuationFit(string text, RichSeg style, PdfPunctuationFit punctuation, PunctuationRoom line,
        Func<string, double> measure, PdfCreateOptions options) {
        if (text.Length == 0) return 0D;
        double fit = Compressed(text);
        if (punctuation.HasFlag(PdfPunctuationFit.Hangs) && IsHangingMark(text[text.Length - 1]))
            fit = Math.Min(fit, text.Length == 1 ? 0D : Compressed(text.Substring(0, text.Length - 1)));
        return fit;

        double Compressed(string part) {
            double width = measure(part);
            double compression = line.Compression + (punctuation.HasFlag(PdfPunctuationFit.Compresses) ? CountCompressibleMarks(part, line.EndsWithCharacter) * MarkCompression(style) : 0D);
            if (compression <= 0D) return width;
            // Only the text around the end decides where the break before it is.
            int start = Math.Max(0, part.Length - 32), previous = 0;
            foreach (int position in OfficeTextLineBreaks.GetBreakPositions(part.Substring(start), allowCjkBreaks: true))
                if (start + position < part.Length) previous = Math.Max(previous, start + position);
            double shorter = previous == 0 ? 0D : measure(part.Substring(0, previous));
            double expansion = punctuation.HasFlag(PdfPunctuationFit.AnyAlignment) ? compression
                : line.Expansion + previous * (GetWordPreferredCharacterCapacity(style, options) ?? 0D);
            return Math.Min(width, Math.Max(width - compression, (width * expansion + shorter * compression) / (expansion + compression)));
        }
    }

    /// <summary>Settles how a line wider than its frame fits: its spaces, marks and gaps give way, or the mark at its end stands out.</summary>
    private static bool TryPlanPunctuationFit(IReadOnlyList<RichSeg> line, double naturalWidth, double availableWidth, double spaceCompression,
        out double overhang, out double compression) {
        overhang = compression = 0D;
        double overflow = naturalWidth - availableWidth;
        RichSeg? last = null;
        double marks = 0D;
        for (int index = 0; index < line.Count; index++) {
            RichSeg segment = line[index];
            if (segment.InlineElement != null) { last = null; continue; }
            if (segment.Text.Length == 0) continue;
            last = segment;
            if (Permits(segment, PdfPunctuationFit.Compresses))
                marks += MarkCompression(line, index);
            if (PermitsGap(line, index) && EndsWithAutomaticGap(segment, FirstCharacter(line, index + 1)))
                marks += AutomaticGap(segment) / 2D;
        }
        if (last == null) return false;
        PdfPunctuationFit punctuation = last.LineBreakRules?.Punctuation ?? PdfPunctuationFit.None;
        char end = last.Text[last.Text.Length - 1];
        bool hangs = punctuation.HasFlag(PdfPunctuationFit.Hangs) && IsHangingMark(end);
        // The empty half of the mark goes past the edge first.
        if (hangs && punctuation.HasFlag(PdfPunctuationFit.Compresses) && IsCompressibleMark(end) && overflow <= MarkCompression(last)) {
            overhang = MarkCompression(last);
            return true;
        }
        if (overflow <= spaceCompression + marks + RichTextWidthTolerance && marks > 0D) {
            compression = Math.Max(0D, overflow - spaceCompression);
            return true;
        }
        if (!hangs || overflow > MarkCompression(last) * 2D + RichTextWidthTolerance) return false;
        overhang = MarkCompression(last) * 2D;
        return true;
    }
}
