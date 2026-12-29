using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private const PdfPunctuationFit EastAsianLineFits = PdfPunctuationFit.Hangs | PdfPunctuationFit.Compresses | PdfPunctuationFit.Gaps;

    /// <summary>What is already on a line when the rest of a word with East Asian text joins it.</summary>
    /// <param name="Segments">The text on the line.</param>
    /// <param name="Room">The width that text can give up and takes on readily.</param>
    /// <param name="Available">The width left for the word, after the spaces before it.</param>
    /// <param name="LeadingSpace">The spaces before the word, which a line that ends there drops.</param>
    /// <param name="LeadingRoom">The width those spaces can give up and take on readily.</param>
    /// <param name="Unfinished">The part of the word that is on the line.</param>
    /// <param name="EndsBeforeText">Whether the line can end before the text.</param>
    /// <param name="Justified">Whether the line is justified.</param>
    private readonly record struct EastAsianLineStart(IReadOnlyList<RichSeg> Segments, PunctuationRoom Room, double Available, double LeadingSpace,
        PunctuationRoom LeadingRoom, string Unfinished, bool EndsBeforeText, bool Justified);

    /// <summary>
    /// Finds where a line ends in a word with East Asian text, whichever runs the word is made of: its marks, the space around its
    /// Latin text and the spaces of the line are weighed together. Returns the number of characters, counted from the start of the
    /// first part, that stay on the line, or null when no part of the word can end the line.
    /// </summary>
    private static int? FindEastAsianLineEnd(IReadOnlyList<RichSeg> parts, EastAsianLineStart line, PdfTextLineBreakRules? precedingRules,
        RichRunKerning runKerning, PdfCreateOptions options, System.Threading.CancellationToken cancellationToken) {
        // Text far past the end of the line does not decide where it ends.
        for (int limit = 128; ; limit *= 4) {
            var taken = new List<RichSeg>();
            int length = 0;
            foreach (RichSeg part in parts) {
                if (length >= limit) break;
                taken.Add(part);
                length += part.Text.Length;
            }
            bool complete = length <= limit && taken.Count == parts.Count;
            string text = string.Concat(taken.Select(part => part.Text));
            if (text.Length > limit) text = text.Substring(0, limit);
            if (FindEastAsianLineEnd(taken, text, complete, line, precedingRules, runKerning, options, cancellationToken, out int? end)) return end;
        }
    }

    private static bool FindEastAsianLineEnd(List<RichSeg> parts, string text, bool complete, EastAsianLineStart line,
        PdfTextLineBreakRules? precedingRules, RichRunKerning runKerning, PdfCreateOptions options, System.Threading.CancellationToken cancellationToken, out int? end) {
        // The width that kerning changes where each part meets the one before it.
        double?[] meetings = new double?[parts.Count];
        PdfTextLineBreakRules defaults = GetDefaultLineBreakRules(options);
        int offset = line.Unfinished.Length;
        string word = line.Unfinished + text;
        List<int> ends = GetLineEndBreakPositions(word, "", dashBreaksOnly: true, ideographicBreaks: true, defaults, cancellationToken, RulesAt).Keys
            .Where(position => position > offset && position < word.Length).Select(position => position - offset).ToList();
        if (complete) ends.Add(text.Length);

        // The widths of the text up to a place grow with it, apart from the hyphen that only a line ending there shows.
        int low = 0, high = ends.Count;
        while (low < high) {
            int middle = (low + high) / 2;
            EastAsianText measured = Measure(ends[middle]);
            if (measured.Width - measured.Hyphen <= line.Available) low = middle + 1; else high = middle;
        }
        while (low > 0 && Measure(ends[low - 1]).Width > line.Available) low--;
        end = null;
        if (low == ends.Count) {
            if (complete) end = text.Length;
            return complete;
        }
        EastAsianText? shorter = low > 0 ? Measure(ends[low - 1]) : null;
        EastAsianText longer = Measure(ends[low]);
        if (low + 1 == ends.Count && !complete) return false;
        if (shorter == null && !line.EndsBeforeText) return true;
        end = Accepts(longer, shorter) ? ends[low] : shorter == null ? 0 : ends[low - 1];
        return true;

        PdfTextLineBreakRules RulesAt(int index) {
            index -= offset;
            if (index < 0) return precedingRules ?? defaults;
            int part = 0;
            while (index >= parts[part].Text.Length) index -= parts[part++].Text.Length;
            return parts[part].LineBreakRules ?? defaults;
        }

        // Compressed marks take the longer text when that changes the line less, in proportion to what it can give up, than
        // stretching it from the shorter one does. The Word 2010 and earlier layouts compare the two changes themselves and
        // leave the marks that the longer text adds out of it.
        bool Accepts(EastAsianText longer, EastAsianText? shorter) {
            if (!line.Justified && !longer.AnyAlignment) return false;
            double overflow = longer.Width - line.Available;
            double slack = shorter is { } text ? line.Available - text.Width : line.Available + line.LeadingSpace;
            double compression = line.Room.Compression + longer.Compression + line.LeadingRoom.Compression;
            double hanging = !longer.Hangs ? 0D : longer.EndsWithCompressedMark ? longer.EndSize / 2D : longer.EndSize;
            if (hanging > 0D && !longer.Compresses && (longer.AnyAlignment || line.Justified)) return overflow <= hanging + RichTextWidthTolerance;
            if (longer.AnyAlignment)
                return overflow <= compression + (longer.Compresses ? hanging : 0D) + RichTextWidthTolerance &&
                    overflow - (longer.MarkSizes - (shorter?.MarkSizes ?? 0D)) <= slack + RichTextWidthTolerance;
            double expansion = line.Room.Expansion + (shorter is { } before ? before.Expansion + line.LeadingRoom.Expansion : 0D);
            return Fits(overflow, compression) || hanging > 0D && (overflow <= hanging + RichTextWidthTolerance ||
                Fits(overflow - hanging, compression - (longer.EndsWithCompressedMark ? longer.EndSize / 2D : 0D)));

            bool Fits(double excess, double room) => excess <= room + RichTextWidthTolerance && excess * expansion <= slack * room;
        }

        EastAsianText Measure(int length) {
            double width = 0D, compression = 0D, expansion = 0D, markSizes = 0D;
            bool followsCharacter = line.Room.EndsWithCharacter, compresses = false;
            // Spaces at the end take no room there, also those of the runs before the last one.
            int paintedLength = PdfTextLineBreakRules.WithoutEndingWideSpaces(text.Substring(0, length)).Length;
            RichSeg? endPart = null;
            int start = 0;
            for (int index = 0; ; index++) {
                RichSeg part = parts[index];
                int taken = Math.Min(part.Text.Length, length - start);
                string piece = taken == part.Text.Length ? part.Text : part.Text.Substring(0, taken);
                PdfPunctuationFit fit = part.LineBreakRules?.Punctuation ?? PdfPunctuationFit.None;
                bool last = start + taken == length;
                string painted = start + taken <= paintedLength ? piece : piece.Substring(0, Math.Max(0, paintedLength - start));
                if (painted.Length > 0) {
                    endPart = part;
                    if (index > 0) width += meetings[index] ??= runKerning.MeasureMeeting(parts[index - 1], part);
                }
                width += MeasureRichText(painted, part.Font, part.NamedFont, part.FontSize, part.Baseline, options, part.FeatureSettings,
                    part.HorizontalTextScaling, part.CharacterSpacing, part.TextDirection);
                bool endsWithGap = taken == part.Text.Length && start + taken < text.Length && EndsWithAutomaticGap(part, text[start + taken]);
                if (endsWithGap && last) width -= AutomaticGap(part);
                else if (endsWithGap) {
                    if (fit.HasFlag(PdfPunctuationFit.Gaps) || Permits(parts[index + 1], PdfPunctuationFit.Gaps)) compression += AutomaticGap(part) / 2D;
                    expansion += AutomaticGap(part);
                }
                bool narrowed = fit.HasFlag(PdfPunctuationFit.Narrowed);
                // Half of the mark is what it has left, so it gets as much back at the end of the line.
                if (narrowed && last) width += MeasureRichText(piece, part.Font, part.NamedFont, part.FontSize, part.Baseline, options, part.FeatureSettings,
                    part.HorizontalTextScaling, part.CharacterSpacing, part.TextDirection);
                int marks = narrowed && !last && !IsClosedUpOpeningMark(part) ? 0 : CountCompressibleMarks(piece, followsCharacter);
                if (fit.HasFlag(PdfPunctuationFit.Compresses)) {
                    compresses = true;
                    compression += marks * MarkCompression(part);
                }
                markSizes += marks * MarkCompression(part) * 2D;
                expansion += piece.Length * (GetWordPreferredCharacterCapacity(part, options) ?? 0D);
                followsCharacter = !IsClosedUpOpeningMark(part);
                start += taken;
                if (!last) continue;
                // A line that ends at an optional hyphen shows it.
                double hyphen = length < text.Length && piece.Length > 0 && piece[piece.Length - 1] == PdfTextLineBreakRules.OptionalHyphen
                    ? MeasureHyphen(part, options) : 0D;
                // A mark before spaces that take no room at the line end still ends the line.
                RichSeg endRun = endPart ?? part;
                PdfPunctuationFit endFit = endRun.LineBreakRules?.Punctuation ?? PdfPunctuationFit.None;
                char character = text[(paintedLength > 0 ? paintedLength : length) - 1];
                bool compressedMark = endFit.HasFlag(PdfPunctuationFit.Compresses) && IsCompressibleMark(character);
                return new EastAsianText(width + hyphen, hyphen, compression, expansion, markSizes, compresses || line.Segments.Any(segment => Permits(segment, PdfPunctuationFit.Compresses)),
                    endFit.HasFlag(PdfPunctuationFit.Hangs) && IsHangingMark(character), compressedMark, MarkCompression(endRun) * 2D,
                    parts.Take(index + 1).Concat(line.Segments).Any(segment => Permits(segment, PdfPunctuationFit.AnyAlignment)));
            }
        }
    }

    /// <summary>The text of a word up to a place where a line can end. The width includes that of the hyphen the line shows there.</summary>
    private readonly record struct EastAsianText(double Width, double Hyphen, double Compression, double Expansion, double MarkSizes, bool Compresses, bool Hangs,
        bool EndsWithCompressedMark, double EndSize, bool AnyAlignment);

    private static double MeasureHyphen(RichSeg part, PdfCreateOptions? options) =>
        MeasureRichText("-", part.Font, part.NamedFont, part.FontSize, part.Baseline, options, part.FeatureSettings,
            part.HorizontalTextScaling, part.CharacterSpacing, part.TextDirection);

    /// <summary>
    /// Drops the space between East Asian and Latin text where the line ends between the two, and gives a mark that closed up
    /// with the one after it its width back. Returns the width taken off the line.
    /// </summary>
    private static double DropEndingAutomaticGap(List<RichSeg> line, char next) {
        if (line.Count == 0) return 0D;
        RichSeg last = line[line.Count - 1];
        bool narrowed = Permits(last, PdfPunctuationFit.Narrowed);
        if (!narrowed && !EndsWithAutomaticGap(last, next)) return 0D;
        double gap = narrowed ? -last.MeasuredWidth : AutomaticGap(last);
        line[line.Count - 1] = last.WithoutEndingGap(gap);
        line[line.Count - 1].LineBreakRules = last.LineBreakRules!.WithPunctuation(last.LineBreakRules.Punctuation & ~(PdfPunctuationFit.EndsWithGap | PdfPunctuationFit.Narrowed));
        return gap;
    }
}
