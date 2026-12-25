namespace OfficeIMO.Pdf;

internal static partial class PdfIncrementalUpdater {
    /// <summary>Smallest text a signature shrinks to, as a share of the requested font size.</summary>
    private const double MinimumSignatureTextScale = 0.4D;
    private static readonly char[] SignatureTextSpace = { ' ' };

    /// <summary>Encoded lines of a signature appearance and where they are drawn.</summary>
    private sealed class SignatureTextLayout {
        internal SignatureTextLayout(PdfReference font, IReadOnlyList<string> encodedLines, double fontSize, double left) {
            Font = font;
            EncodedLines = encodedLines;
            FontSize = fontSize;
            Left = left;
        }

        internal PdfReference Font { get; }
        internal IReadOnlyList<string> EncodedLines { get; }
        internal double FontSize { get; }
        internal double Left { get; }
        internal double Leading => FontSize * 1.2D;
        internal double TextHeight => MeasureHeight(EncodedLines.Count, FontSize);

        internal static double MeasureHeight(int lines, double fontSize) => fontSize + ((lines - 1) * fontSize * 1.2D);
    }

    private static SignatureTextLayout CreateSignatureTextLayout(PdfEmbeddedFont font, string text, double fontSize,
        double left, double availableWidth, double availableHeight,
        Dictionary<int, PdfIndirectObject> objects, ref int nextObjectNumber, HashSet<int> changedObjects,
        CancellationToken cancellationToken) {
        PdfTrueTypeFontProgram program = PdfFontProgramCache.GetTrueType(font.DataSnapshot, font.FontName);
        string[] paragraphs = text.Replace("\r\n", "\n").Replace('\r', '\n').Replace('\t', ' ').Split('\n');

        // Long text wraps first and gets smaller only when the wrapped lines are too tall.
        double size = fontSize, minimum = fontSize * MinimumSignatureTextScale;
        List<string> lines = WrapSignatureText(program, paragraphs, size, availableWidth, cancellationToken);
        while (size > minimum && SignatureTextLayout.MeasureHeight(lines.Count, size) > availableHeight) {
            size = Math.Max(minimum, size * 0.95D);
            lines = WrapSignatureText(program, paragraphs, size, availableWidth, cancellationToken);
        }

        string[] encoded = lines.Select(line => line.Length == 0 ? string.Empty : program.EncodeTextAsGlyphHex(line)).ToArray();
        int first = nextObjectNumber;
        int fontFile = nextObjectNumber++;
        int descriptor = nextObjectNumber++;
        int descendant = nextObjectNumber++;
        int toUnicode = nextObjectNumber++;
        int type0 = nextObjectNumber++;
        PdfFormFiller.MaterializeEmbeddedTextAppearanceFont(objects, program, fontFile, descriptor,
            descendant, toUnicode, type0);
        for (int number = first; number < nextObjectNumber; number++) changedObjects.Add(number);
        return new SignatureTextLayout(new PdfReference(type0, 0), encoded, size, left);
    }

    private static List<string> WrapSignatureText(PdfTrueTypeFontProgram program, string[] paragraphs, double fontSize, double width,
        CancellationToken cancellationToken) {
        bool Fits(string value) => program.MeasureTextWidth(value, fontSize) <= width;
        var lines = new List<string>();
        foreach (string paragraph in paragraphs) {
            if (paragraph.Length == 0 || Fits(paragraph)) {
                lines.Add(paragraph);
                continue;
            }

            string line = string.Empty;
            foreach (string word in paragraph.Split(SignatureTextSpace, StringSplitOptions.RemoveEmptyEntries)) {
                cancellationToken.ThrowIfCancellationRequested();
                string joined = line.Length == 0 ? word : line + " " + word;
                if (Fits(joined)) {
                    line = joined;
                    continue;
                }

                if (line.Length > 0) lines.Add(line);
                line = word;
                // A word wider than the signature breaks between characters.
                if (Fits(line)) continue;
                int[] starts = System.Globalization.StringInfo.ParseCombiningCharacters(word);
                int first = 0;
                while (first < starts.Length - 1 && !Fits(word.Substring(starts[first]))) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = CountFitting(word, starts, first);
                    lines.Add(word.Substring(starts[first], starts[first + count] - starts[first]));
                    first += count;
                }
                line = word.Substring(starts[first]);
            }
            if (line.Length > 0) lines.Add(line);
        }
        return lines;

        // The most characters that fit on a line, and at least one. Doubling first keeps every measured piece about a line long.
        int CountFitting(string word, int[] starts, int first) {
            int remaining = starts.Length - 1 - first, fitting = 1, tooMany = 2;
            while (tooMany <= remaining && FitsCount(tooMany)) {
                fitting = tooMany;
                tooMany *= 2;
            }
            tooMany = Math.Min(tooMany, remaining + 1);
            while (tooMany - fitting > 1) {
                int middle = (fitting + tooMany) / 2;
                if (FitsCount(middle)) fitting = middle;
                else tooMany = middle;
            }
            return fitting;

            bool FitsCount(int count) => Fits(word.Substring(starts[first], starts[first + count] - starts[first]));
        }
    }
}
