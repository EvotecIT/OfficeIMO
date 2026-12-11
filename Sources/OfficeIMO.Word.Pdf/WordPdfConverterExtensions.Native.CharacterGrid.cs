using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// A section grid of lines and characters sets the pitch of East Asian characters: each takes whole grid cells of
        /// the Normal style's font size plus the grid's character spacing (charSpace, in 1/4096 points), so a negative
        /// charSpace fits more characters on a line. Other characters keep their own advance, and a paragraph or run that
        /// turns off snapToGrid keeps every character's own advance.
        /// </summary>
        private static List<PdfCore.PdfTextRun> ApplyNativeCharacterGrid(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs,
            NativeDocumentDefaults nativeDefaults, NativeTableStyleDefaults? table = null, HashSet<PdfCore.PdfTextRun>? offGrid = null) {
            if (runs.Count == 0 || GetNativeCharacterGridPitch(paragraph, nativeDefaults, table) is not { } grid) return runs;
            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            foreach (PdfCore.PdfTextRun run in runs) {
                string text = run.Text;
                if (run.InlineElement != null || string.IsNullOrEmpty(text) || offGrid?.Contains(run) == true) {
                    result.Add(run);
                    continue;
                }
                double fontSize = (run.FontSize?.ToPoints()) ?? nativeDefaults.FontSize;
                int cells = Math.Max(1, (int)Math.Ceiling(fontSize / grid.BaseSize - .001D));
                double gridSpacing = run.CharacterSpacing.ToPoints() + cells * grid.Pitch - fontSize;
                int start = 0;
                while (start < text.Length) {
                    bool eastAsian = IsNativeGridCharacter(text, start);
                    int end = start;
                    while (end < text.Length && IsNativeGridCharacter(text, end) == eastAsian) end += char.IsHighSurrogate(text[end]) && end + 1 < text.Length ? 2 : 1;
                    PdfCore.PdfTextRun segment = start == 0 && end == text.Length ? run : run.WithText(text.Substring(start, end - start));
                    result.Add(eastAsian ? segment.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(gridSpacing)) : segment);
                    start = end;
                }
            }
            return result;
        }

        private readonly record struct NativeCharacterGrid(double BaseSize, double Pitch);

        private static NativeCharacterGrid? GetNativeCharacterGridPitch(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults,
            NativeTableStyleDefaults? table) {
            // snapToGrid comes from the paragraph, its style chain, the table style or the document defaults.
            if (ResolveNativeParagraphSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table).SnapToGrid == false)
                return null;
            OfficeXmlNode grid = ResolveNativeFrameSourceParagraph(paragraph).GetBodySection()?.Node().WChild("docGrid") ?? default;
            if (grid.WAttr("type") is not ("linesAndChars" or "snapToChars")) return null;
            // The chain runs from the root style to the default style, so the most derived size wins.
            double baseSize = nativeDefaults.FontSize;
            foreach (OfficeXmlNode style in GetNativeParagraphStyleChain(paragraph._document, null)) {
                if (WordXml.ParseInt32(style.WChild("rPr").WChild("sz").WVal()) is int halfPoints && halfPoints > 0)
                    baseSize = halfPoints / 2D;
            }
            double pitch = baseSize + (WordXml.ParseInt32(grid.WAttr("charSpace")) ?? 0) / 4096D;
            return pitch > 0D ? new NativeCharacterGrid(baseSize, pitch) : null;
        }

        private static bool IsNativeGridCharacter(string text, int index) {
            char value = text[index];
            if (char.IsHighSurrogate(value) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1])) {
                int codePoint = char.ConvertToUtf32(value, text[index + 1]);
                return codePoint >= 0x20000 && codePoint <= 0x3FFFF;
            }
            return value >= 0x1100 && value <= 0x11FF || value >= 0x2E80 && value <= 0xA4CF ||
                value >= 0xAC00 && value <= 0xD7AF || value >= 0xF900 && value <= 0xFAFF ||
                value >= 0xFE30 && value <= 0xFE4F || value >= 0xFF00 && value <= 0xFF60 || value >= 0xFFE0 && value <= 0xFFE6;
        }
    }
}
