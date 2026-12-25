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
        Dictionary<int, PdfIndirectObject> objects, ref int nextObjectNumber, HashSet<int> changedObjects) {
        PdfTrueTypeFontProgram program = PdfFontProgramCache.GetTrueType(font.DataSnapshot, font.FontName);
        string[] paragraphs = text.Replace("\r\n", "\n").Replace('\r', '\n').Replace('\t', ' ').Split('\n');

        // Long text wraps first and gets smaller only when the wrapped lines are too tall.
        double size = fontSize, minimum = fontSize * MinimumSignatureTextScale;
        List<string> lines = WrapSignatureText(program, paragraphs, size, availableWidth);
        while (size > minimum && SignatureTextLayout.MeasureHeight(lines.Count, size) > availableHeight) {
            size = Math.Max(minimum, size * 0.95D);
            lines = WrapSignatureText(program, paragraphs, size, availableWidth);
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

    private static List<string> WrapSignatureText(PdfTrueTypeFontProgram program, string[] paragraphs, double fontSize, double width) {
        bool Fits(string value) => program.MeasureTextWidth(value, fontSize) <= width;
        var lines = new List<string>();
        foreach (string paragraph in paragraphs) {
            if (paragraph.Length == 0 || Fits(paragraph)) {
                lines.Add(paragraph);
                continue;
            }

            string line = string.Empty;
            foreach (string word in paragraph.Split(SignatureTextSpace, StringSplitOptions.RemoveEmptyEntries)) {
                string joined = line.Length == 0 ? word : line + " " + word;
                if (Fits(joined)) {
                    line = joined;
                    continue;
                }

                if (line.Length > 0) lines.Add(line);
                line = word;
                // A word wider than the signature breaks between characters.
                while (!Fits(line)) {
                    int[] starts = System.Globalization.StringInfo.ParseCombiningCharacters(line);
                    int count = starts.Length - 1;
                    while (count > 1 && !Fits(line.Substring(0, starts[count]))) count--;
                    if (count < 1) break;
                    lines.Add(line.Substring(0, starts[count]));
                    line = line.Substring(starts[count]);
                }
            }
            if (line.Length > 0) lines.Add(line);
        }
        return lines;
    }
}
