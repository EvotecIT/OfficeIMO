using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// A section grid of lines and characters adds its character spacing (charSpace, in 1/4096 points) to every character,
        /// whatever its size; where single and double byte characters are balanced, a Latin character takes half of it.
        /// A grid that snaps to characters gives each East Asian character whole cells of the Normal style's font size plus
        /// that spacing instead, and other characters keep their own advance. A paragraph or run that turns off snapToGrid
        /// keeps every character's own advance.
        /// </summary>
        private static List<PdfCore.PdfTextRun> ApplyNativeCharacterGrid(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs,
            NativeDocumentDefaults nativeDefaults, NativeTableStyleDefaults? table = null, HashSet<PdfCore.PdfTextRun>? offGrid = null) {
            if (runs.Count == 0 || GetNativeCharacterGridPitch(paragraph, nativeDefaults, table) is not { } grid) return runs;
            // Balancing doubles the spacing of double byte characters afterwards.
            double share = BalancesNativeCharacterWidths(paragraph._document) ? .5D : 1D;
            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            foreach (PdfCore.PdfTextRun run in runs) {
                string text = run.Text;
                if (run.InlineElement != null || string.IsNullOrEmpty(text) || offGrid?.Contains(run) == true) {
                    result.Add(run);
                    continue;
                }
                double spacing = run.CharacterSpacing.ToPoints();
                if (!grid.SnapsToCharacters) {
                    double added = (grid.Pitch - grid.BaseSize) * share;
                    result.Add(added == 0D ? run : run.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(spacing + added)));
                    continue;
                }
                double fontSize = (run.FontSize?.ToPoints()) ?? nativeDefaults.FontSize;
                double cells = Math.Max(1D, Math.Ceiling((fontSize + spacing / share) / grid.Pitch - .001D));
                double gridSpacing = (cells * grid.Pitch - fontSize) * share;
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

        private readonly record struct NativeCharacterGrid(double BaseSize, double Pitch, bool SnapsToCharacters);

        /// <summary>
        /// Records the projected runs whose source run turns off snapToGrid. Text of one source run can merge into the
        /// previous projected run; the merge keeps a shared grid state, and text with a different state is split off again.
        /// </summary>
        private sealed class NativeOffGridRuns {
            private WordParagraph? _source;
            private PdfCore.PdfTextRun? _anchor;
            private int _start;

            internal HashSet<PdfCore.PdfTextRun>? Runs { get; private set; }

            /// <summary>Closes the runs projected from the current source run and starts the next one, if any.</summary>
            internal void Next(List<PdfCore.PdfTextRun> result, WordParagraph? source) {
                if (_source != null) Close(result, _source);
                _source = source;
                _start = result.Count;
                _anchor = _start > 0 ? result[_start - 1] : null;
            }

            private void Close(List<PdfCore.PdfTextRun> result, WordParagraph source) {
                bool off = ResolveNativeRunOnOffValue(source, GetNativeRunProperties(source), "snapToGrid") == false;
                if (_anchor != null && _start <= result.Count && !ReferenceEquals(result[_start - 1], _anchor)) {
                    PdfCore.PdfTextRun merged = result[_start - 1];
                    bool anchorOff = Runs?.Contains(_anchor) == true;
                    if (anchorOff != off && merged.Text.Length > _anchor.Text.Length &&
                        merged.Text.StartsWith(_anchor.Text, StringComparison.Ordinal)) {
                        result[_start - 1] = _anchor;
                        result.Insert(_start, merged.WithText(merged.Text.Substring(_anchor.Text.Length)));
                    } else if (anchorOff) {
                        // The merged run replaces the anchor in the list, so only the merged run stays recorded.
                        Runs!.Remove(_anchor);
                        Mark(merged);
                    }
                }
                if (!off) return;
                for (int index = _start; index < result.Count; index++) Mark(result[index]);
            }

            private void Mark(PdfCore.PdfTextRun run) => (Runs ??= new HashSet<PdfCore.PdfTextRun>()).Add(run);
        }

        private static NativeCharacterGrid? GetNativeCharacterGridPitch(WordParagraph paragraph, NativeDocumentDefaults nativeDefaults,
            NativeTableStyleDefaults? table) {
            OfficeXmlNode grid = ResolveNativeFrameSourceParagraph(paragraph).GetBodySection()?.Node().WChild("docGrid") ?? default;
            string? type = grid.WAttr("type");
            if (type is not ("linesAndChars" or "snapToChars")) return null;
            // snapToGrid comes from the paragraph, its style chain, the table style or the document defaults.
            if (ResolveNativeParagraphSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table).SnapToGrid == false)
                return null;
            // The chain runs from the root style to the default style, so the most derived size wins.
            double baseSize = nativeDefaults.FontSize;
            foreach (OfficeXmlNode style in GetNativeParagraphStyleChain(paragraph._document, null)) {
                if (WordXml.ParseInt32(style.WChild("rPr").WChild("sz").WVal()) is int halfPoints && halfPoints > 0)
                    baseSize = halfPoints / 2D;
            }
            double pitch = baseSize + (WordXml.ParseInt32(grid.WAttr("charSpace")) ?? 0) / 4096D;
            return pitch > 0D ? new NativeCharacterGrid(baseSize, pitch, type == "snapToChars") : null;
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
