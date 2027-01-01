using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        // Word separates East Asian text from Latin letters and digits by a quarter of the character size.
        private const double NativeEastAsianTextSpacing = .25D;

        /// <summary>
        /// Word breaks lines between ideographs from the Word 2010 layout on, and in older ones when the default East Asian font is an East Asian one.
        /// Otherwise an unspaced stretch of ideographs is one word.
        /// </summary>
        private static bool UsesNativeEastAsianLayout(WordDocument document) =>
            document.SourceFormat != WordFileFormat.Doc && !UsesNativeWord2007Layout(document) || HasNativeEastAsianDefaultFont(document);

        // The document's default font decides, whatever fonts its styles and runs name. The font table describes one Word does not know.
        private static bool HasNativeEastAsianDefaultFont(WordDocument document) {
            string? family = GetNativeRunFontFamilies(document, document.StylesNode().WChild("docDefaults").WChild("rPrDefault")
                .WChild("rPr").WChild("rFonts")).EastAsia;
            return NativeLineBreaks.IsEastAsianFont(family) || !string.IsNullOrWhiteSpace(family) &&
                !PdfCore.PdfStandardFontMapper.TryMapFontFamily(OfficeFontFamilyParser.Quote(family!), out _) &&
                document.FontTableNode().WElements("font").Any(font => string.Equals(font.WAttr("name"), family, StringComparison.OrdinalIgnoreCase) &&
                    font.WChild("charset").WAttr("val") is "80" or "81" or "82" or "86" or "88");
        }

        /// <summary>
        /// States the direction of every run once the paragraph is right-to-left or a run is marked so. Word orders text by these
        /// marks: a run without one reads left-to-right, whatever its letters.
        /// </summary>
        private static List<PdfCore.PdfTextRun> StateNativeTextDirections(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs) {
            runs = JoinNativeEmoji(JoinNativeArabicLetters(runs));
            bool rightToLeft = IsNativeBiDiParagraph(paragraph);
            if (!rightToLeft && !runs.Any(run => run.Embedding.HasValue)) return runs;
            foreach (PdfCore.PdfTextRun run in runs)
                if (run.InlineElement == null) run.Embedding = new PdfCore.PdfTextEmbedding(run.Embedding?.RightToLeft == true, rightToLeft);
            return runs;
        }

        /// <summary>Arabic letters connect across runs of the same format, so a word that editing split is set as one.</summary>
        private static List<PdfCore.PdfTextRun> JoinNativeArabicLetters(List<PdfCore.PdfTextRun> runs) {
            static bool IsArabic(char character) => character is >= '\u0600' and <= '\u08FF';
            static bool Connects(PdfCore.PdfTextRun previous, PdfCore.PdfTextRun run) =>
                previous.InlineElement == null && run.InlineElement == null && previous.Text.Length > 0 && run.Text.Length > 0 &&
                IsArabic(previous.Text[previous.Text.Length - 1]) && IsArabic(run.Text[0]) && CanMergeNativeCellTextRuns(previous, run);
            List<PdfCore.PdfTextRun>? joined = null;
            for (int start = 0, end; start < runs.Count; start = end) {
                for (end = start + 1; end < runs.Count && Connects(runs[end - 1], runs[end]); end++) { }
                if (end - start > 1) {
                    joined ??= runs.GetRange(0, start);
                    joined.Add(runs[start].WithText(string.Concat(runs.Skip(start).Take(end - start).Select(run => run.Text))));
                } else joined?.Add(runs[start]);
            }
            return joined ?? runs;
        }

        /// <summary>
        /// An emoji that a joiner builds from several characters is one glyph in the font of its first character, also when editing
        /// split it into runs of different fonts. Runs of another size, style or color stay on their own.
        /// </summary>
        private static List<PdfCore.PdfTextRun> JoinNativeEmoji(List<PdfCore.PdfTextRun> runs) {
            const char joiner = '\u200D';
            List<PdfCore.PdfTextRun>? joined = null;
            // The run that holds the emoji so far. A run that gives it all its text is left empty.
            int owner = 0;
            for (int index = 1; index < runs.Count; index++) {
                PdfCore.PdfTextRun previous = (joined ?? runs)[owner], run = runs[index];
                int end = 0;
                if (previous.InlineElement == null && run.InlineElement == null && run.Text.Length > 0 && HaveSameLook(previous, run)) {
                    if (previous.Text.Length > 1 && previous.Text[previous.Text.Length - 1] == joiner && EndsInEmoji(previous.Text.Substring(0, previous.Text.Length - 1)))
                        end = MeasureEmoji(run.Text, 0);
                    else if (run.Text[0] == joiner && EndsInEmoji(previous.Text) && run.Text.Length == 1 && index + 1 < runs.Count &&
                             runs[index + 1].InlineElement == null && HaveSameLook(previous, runs[index + 1]) && MeasureEmoji(runs[index + 1].Text, 0) > 0) end = 1;
                    if (end > 0 || EndsInEmoji(previous.Text))
                        while (end < run.Text.Length && run.Text[end] == joiner && MeasureEmoji(run.Text, end + 1) is > 0 and int length) end += 1 + length;
                }
                if (end > 0) {
                    joined ??= new List<PdfCore.PdfTextRun>(runs);
                    joined[owner] = previous.WithText(previous.Text + run.Text.Substring(0, end));
                    joined[index] = run.WithText(run.Text.Substring(end));
                    if (end == run.Text.Length) continue;
                }
                owner = index;
            }
            return joined ?? runs;

            static bool HaveSameLook(PdfCore.PdfTextRun previous, PdfCore.PdfTextRun run) => previous.Bold == run.Bold && previous.Italic == run.Italic &&
                NullableDoubleEquals(previous.FontSize?.ToPoints(), run.FontSize?.ToPoints()) && Equals(previous.Color, run.Color);

            // An emoji or a symbol that can be one, with its skin tone and its choice of the colored form.
            static int MeasureEmoji(string text, int start) {
                if (start >= text.Length) return 0;
                int end = start + (text[start] is '\uD83C' or '\uD83D' or '\uD83E' && start + 1 < text.Length && char.IsLowSurrogate(text[start + 1]) ? 2
                    : text[start] is >= '\u2190' and <= '\u2BFF' ? 1 : 0);
                if (end == start) return 0;
                if (end + 1 < text.Length && text[end] == '\uD83C' && text[end + 1] is >= '\uDFFB' and <= '\uDFFF') end += 2;
                if (end < text.Length && text[end] == '\uFE0F') end++;
                return end - start;
            }
        }

        private static bool EndsInEmoji(string text) => text.Length > 1 && (text[text.Length - 1] == '\uFE0F' ||
            text[text.Length - 1] is >= '\u2190' and <= '\u2BFF' && text[text.Length - 2] == '\u200D' ||
            char.IsLowSurrogate(text[text.Length - 1]) && text[text.Length - 2] is '\uD83C' or '\uD83D' or '\uD83E');

        /// <summary>Adds the space of autoSpaceDE (letters) and autoSpaceDN (digits) where East Asian and Latin text meet.</summary>
        private static List<PdfCore.PdfTextRun> ApplyNativeEastAsianSpacing(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, NativeTableStyleDefaults? table = null) =>
            WidenNativeGlyphs(SpaceNativeEastAsianText(paragraph, runs, nativeDefaults, nativeFontMap, table), nativeFontMap);

        /// <summary>
        /// Without a bold face Windows thickens the letters of the regular one, and each becomes a font unit wider. That shows in
        /// East Asian fonts whose square has only 256 units. An emoji keeps the width of the font Word draws it with.
        /// </summary>
        private static List<PdfCore.PdfTextRun> WidenNativeGlyphs(List<PdfCore.PdfTextRun> runs, NativeFontMap? fonts) {
            if (fonts == null) return runs;
            List<PdfCore.PdfTextRun>? widened = null;
            for (int index = 0; index < runs.Count; index++) {
                PdfCore.PdfTextRun run = runs[index];
                if (run.InlineElement == null && !string.IsNullOrEmpty(run.Text) &&
                    ((run.Bold ? fonts.WidenSyntheticBold(run) : null) ?? fonts.SquareMissingEmoji(run)) is { } parts) {
                    widened ??= runs.GetRange(0, index);
                    widened.AddRange(parts);
                } else widened?.Add(run);
            }
            return widened ?? runs;
        }

        private static List<PdfCore.PdfTextRun> SpaceNativeEastAsianText(WordParagraph paragraph, List<PdfCore.PdfTextRun> runs,
            NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap, NativeTableStyleDefaults? table) {
            runs = WidenNativeBalancedSpaces(runs, nativeDefaults);
            if (!runs.Any(run => run.InlineElement == null && ContainsNativeDoubleByteText(run.Text)) ||
                !UsesNativeEastAsianLayout(paragraph._document)) return runs;
            if (BalancesNativeCharacterWidths(paragraph._document))
                runs = DoubleNativeEastAsianCharacterSpacing(runs);
            runs = NarrowNativeMarkPairs(runs, nativeDefaults, nativeFontMap);
            NativeParagraphSpacing spacing = ResolveNativeParagraphSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table);
            bool letters = spacing.AutoSpaceLetters ?? true;
            bool digits = spacing.AutoSpaceDigits ?? true;
            if (!letters && !digits || !HasNativeEastAsianDefaultFont(paragraph._document)) return runs;

            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            string? previous = null;
            // Runs without text, such as a paragraph mark's strut, can follow the run that takes the space.
            int previousIndex = -1;
            foreach (PdfCore.PdfTextRun run in runs) {
                if (run.InlineElement != null) {
                    previous = null;
                    result.Add(run);
                    continue;
                }
                string text = run.Text;
                if (string.IsNullOrEmpty(text)) {
                    result.Add(run);
                    continue;
                }
                if (previous != null && TakesSpace(previous, previous.Length, text, 0)) {
                    PdfCore.PdfTextRun last = result[previousIndex];
                    result.RemoveAt(previousIndex);
                    InsertSpaced(previousIndex, last, last.Text);
                }
                int start = 0;
                for (int index = NativeCharacterLength(text, 0); index < text.Length; index += NativeCharacterLength(text, index)) {
                    if (!TakesSpace(text, index, text, index)) continue;
                    InsertSpaced(result.Count, run, text.Substring(start, index - start));
                    start = index;
                }
                result.Add(start == 0 ? run : run.WithText(text.Substring(start)));
                previous = text;
                previousIndex = result.Count - 1;
            }
            return result;

            // Compares the character that ends at one position with the one that starts at the other.
            bool TakesSpace(string before, int end, string after, int start) {
                int left = NativeCodePoint(before, NativeLastCharacterStart(before, end)), right = NativeCodePoint(after, start);
                int latin = IsNativeIdeographOrKana(left) ? right : IsNativeIdeographOrKana(right) ? left : 0;
                return latin is >= '0' and <= '9' ? digits : letters && latin < 0x0530 && char.IsLetter((char)latin);
            }

            // The space follows the text's last character.
            void InsertSpaced(int index, PdfCore.PdfTextRun run, string text) {
                double space = MeasureNativeFontSize(run, nativeDefaults, nativeFontMap) * NativeEastAsianTextSpacing;
                if (run.ShowsPageNumber) {
                    result.Insert(index, run.WithEndSpacing(space));
                    return;
                }
                int last = NativeLastCharacterStart(text, text.Length);
                if (last > 0) result.Insert(index++, run.WithText(text.Substring(0, last)));
                PdfCore.PdfTextRun spaced = run.WithText(text.Substring(last)).WithCharacterSpacing(
                    global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() + space));
                spaced.LineBreakRules = (spaced.LineBreakRules ?? PdfCore.PdfTextLineBreakRules.Default).EndingWithGap;
                result.Insert(index, spaced);
            }
        }

        // Full-width brackets with an empty half before (opening) or after them (closing), and the marks that fill the first half
        // of their square in Japanese and Simplified Chinese text.
        private const string NativeOpeningBrackets = "\u3008\u300A\u300C\u300E\u3010\u3014\uFF08\uFF3B\uFF5B";
        private const string NativeClosingBrackets = "\u3009\u300B\u300D\u300F\u3011\u3015\uFF09\uFF3D\uFF5D";
        private const string NativePauseMarks = "\u3001\u3002\uFF0C\uFF0E";
        private const string NativeColons = "\uFF1A\uFF1B";

        /// <summary>
        /// In kerned text Word closes up two adjacent full-width marks when an empty half of the first one meets the second or
        /// both leave one: the first mark gives up half of its width, its character spacing included.
        /// </summary>
        private static List<PdfCore.PdfTextRun> NarrowNativeMarkPairs(List<PdfCore.PdfTextRun> runs, NativeDocumentDefaults nativeDefaults, NativeFontMap? fonts) {
            if (nativeDefaults.LineBreaks == null || !runs.Any(IsKerned)) return runs;
            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                PdfCore.PdfTextRun run = runs[runIndex];
                if (!IsKerned(run)) {
                    result.Add(run);
                    continue;
                }
                string text = run.Text;
                int start = 0;
                for (int index = 0; index < text.Length; index++) {
                    PdfCore.PdfTextRun? next = index + 1 < text.Length ? run : NextTextRun(runIndex);
                    if (next == null || !IsKerned(next) ||
                        !ClosesNativeMarkPair(text[index], next.Text[index + 1 < text.Length ? index + 1 : 0], run.LineBreakRules!.MarkPairs) ||
                        !IsFullWidth(run, text[index]) || !IsFullWidth(next, next.Text[index + 1 < text.Length ? index + 1 : 0])) continue;
                    if (index > start) result.Add(run.WithText(text.Substring(start, index - start)));
                    double size = MeasureNativeFontSize(run, nativeDefaults, fonts), spacing = run.CharacterSpacing.ToPoints();
                    PdfCore.PdfTextRun mark = run.WithText(text.Substring(index, 1)).WithCharacterSpacing(
                        global::OfficeIMO.OfficeLength.Points(spacing - (size * run.HorizontalTextScaling / 100D + spacing) / 2D));
                    mark.LineBreakRules = nativeDefaults.LineBreaks.WithNarrowedMark(run.LineBreakRules!);
                    result.Add(mark);
                    start = index + 1;
                }
                if (start < text.Length) result.Add(start == 0 ? run : run.WithText(text.Substring(start)));
            }
            return result;

            static bool IsKerned(PdfCore.PdfTextRun run) => run.InlineElement == null && run.Text.Length > 0 &&
                run.LineBreakRules is { MarkPairs: not PdfCore.PdfMarkPairs.None } && run.FeatureSettings.TryGetValue("kern", out int kerning) && kerning != 0;

            // Runs without text, such as a paragraph mark's strut, do not separate two marks.
            PdfCore.PdfTextRun? NextTextRun(int index) {
                while (++index < runs.Count && runs[index].InlineElement == null)
                    if (runs[index].Text.Length > 0) return runs[index];
                return null;
            }

            // Marks take part only where their font draws them as wide as an ideograph. A proportional font has no empty half to give up.
            // Without the font, quotation marks count as narrow and the others as wide.
            bool IsFullWidth(PdfCore.PdfTextRun run, char mark) =>
                fonts?.MeasureText(run.WithText(mark.ToString()).WithCharacterSpacing(default)) is { } width
                    ? width >= MeasureNativeFontSize(run, nativeDefaults, fonts) * run.HorizontalTextScaling / 100D * .99D
                    : mark is not (>= '\u2018' and <= '\u201D');
        }

        private static double MeasureNativeFontSize(PdfCore.PdfTextRun run, NativeDocumentDefaults nativeDefaults, NativeFontMap? fonts) =>
            fonts?.MeasureFontSize(run, nativeDefaults.FontSize) ?? run.FontSize?.ToPoints() ?? nativeDefaults.FontSize;

        private static bool ClosesNativeMarkPair(char first, char second, PdfCore.PdfMarkPairs pairs) {
            bool quotes = pairs is PdfCore.PdfMarkPairs.Japanese or PdfCore.PdfMarkPairs.SimplifiedChinese;
            bool opens = Opens(second);
            if (Opens(first)) return opens;
            bool closing = Closes(first), pauses = NativePauseMarks.IndexOf(first) >= 0, colon = NativeColons.IndexOf(first) >= 0;
            return pairs switch {
                PdfCore.PdfMarkPairs.Brackets => closing && (opens || Closes(second)),
                PdfCore.PdfMarkPairs.TraditionalChinese => opens && (closing || pauses || colon) ||
                    closing && (Closes(second) || NativePauseMarks.IndexOf(second) >= 0 || NativeColons.IndexOf(second) >= 0),
                PdfCore.PdfMarkPairs.Japanese => opens && (colon || first == '\u30FB') || (closing || pauses) &&
                    (opens || Closes(second) || NativePauseMarks.IndexOf(second) >= 0 || NativeColons.IndexOf(second) >= 0 || second == '\u30FB'),
                PdfCore.PdfMarkPairs.SimplifiedChinese => (closing || pauses || colon || first == '\uFF01') &&
                    (opens || Closes(second) || NativePauseMarks.IndexOf(second) >= 0 || NativeColons.IndexOf(second) >= 0 || second == '\uFF01'),
                _ => false
            };

            bool Opens(char mark) => NativeOpeningBrackets.IndexOf(mark) >= 0 || quotes && mark is '\u2018' or '\u201C';
            bool Closes(char mark) => NativeClosingBrackets.IndexOf(mark) >= 0 || quotes && mark is '\u2019' or '\u201D';
        }

        /// <summary>
        /// Balancing single and double byte characters counts an East Asian character or full-width mark as two, so it takes the run's
        /// character spacing twice.
        /// </summary>
        private static List<PdfCore.PdfTextRun> DoubleNativeEastAsianCharacterSpacing(List<PdfCore.PdfTextRun> runs) {
            if (!runs.Any(run => run.InlineElement == null && run.CharacterSpacing.ToPoints() != 0D && run.Text.Any(IsNativeDoubleByte))) return runs;
            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            foreach (PdfCore.PdfTextRun run in runs) {
                if (run.InlineElement != null || run.CharacterSpacing.ToPoints() == 0D || !run.Text.Any(IsNativeDoubleByte)) {
                    result.Add(run);
                    continue;
                }
                for (int start = 0, end; start < run.Text.Length; start = end) {
                    bool wide = IsNativeDoubleByte(run.Text[start]);
                    for (end = start + NativeCharacterLength(run.Text, start);
                         end < run.Text.Length && IsNativeDoubleByte(run.Text[end]) == wide;) end += NativeCharacterLength(run.Text, end);
                    PdfCore.PdfTextRun part = run.WithText(run.Text.Substring(start, end - start));
                    result.Add(wide ? part.WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() * 2D)) : part);
                }
            }
            return result;
        }

        // Ideographs, kana and full-width forms with their marks, single Korean and phonetic letters and signs in circles or squares.
        // Dashes, ellipses, quotation marks, half-width kana and Hangul syllables count once.
        private static bool IsNativeDoubleByte(char value) => char.IsSurrogate(value) ? value is >= '\uD840' and <= '\uD8BF' or >= '\uDC00'
            : IsNativeIdeographOrKana(value) || value is >= '\u3000' and <= '\u303F' or '\u30FB' or >= '\u3100' and <= '\u33FF' or >= '\uFF01' and <= '\uFF60';

        private static bool BalancesNativeCharacterWidths(WordDocument document) =>
            ReadNativeOnOff(document.SettingsNode().WChild("compat").WChild("balanceSingleByteDoubleByteWidth")) == true;

        /// <summary>
        /// Balancing single and double byte characters makes a space half as wide as an East Asian character where it stands
        /// next to one, next to another space or a tab, or at the start of the paragraph. It takes twice the run's character
        /// spacing there. A space between two Latin words keeps the width of its font.
        /// </summary>
        private static List<PdfCore.PdfTextRun> WidenNativeBalancedSpaces(List<PdfCore.PdfTextRun> runs, NativeDocumentDefaults nativeDefaults) {
            if (nativeDefaults.LineBreaks == null || !runs.Any(run => IsBalanced(run) && run.Text.IndexOf(' ') >= 0)) return runs;
            var result = new List<PdfCore.PdfTextRun>(runs.Count);
            bool afterWide = true;
            for (int runIndex = 0; runIndex < runs.Count; runIndex++) {
                PdfCore.PdfTextRun run = runs[runIndex];
                if (run.InlineElement != null) afterWide = false;
                if (run.InlineElement != null || run.Text.Length == 0) {
                    result.Add(run);
                    continue;
                }
                string text = run.Text;
                int start = 0;
                for (int index = 0, next; index < text.Length; index = next) {
                    next = index + NativeCharacterLength(text, index);
                    if (text[index] == ' ' && IsBalanced(run) && (afterWide || StartsWide(runIndex, next))) {
                        if (index > start) result.Add(run.WithText(text.Substring(start, index - start)));
                        PdfCore.PdfTextRun space = run.WithText(" ").WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(run.CharacterSpacing.ToPoints() * 2D));
                        space.LineBreakRules = nativeDefaults.LineBreaks.WithWideSpaces(run.LineBreakRules!);
                        result.Add(space);
                        start = next;
                    }
                    afterWide = IsWide(run, index);
                }
                if (start < text.Length) result.Add(start == 0 ? run : run.WithText(text.Substring(start)));
            }
            return result;

            static bool IsBalanced(PdfCore.PdfTextRun run) => run.InlineElement == null &&
                run.LineBreakRules?.Punctuation.HasFlag(PdfCore.PdfPunctuationFit.BalancedSpaces) == true;

            // Whether the character makes a space next to it wide.
            static bool IsWide(PdfCore.PdfTextRun run, int index) => run.Text[index] is ' ' or '\t' or '\n' || IsBalanced(run) &&
                ClassifyNativeCharacter(NativeCodePoint(run.Text, index), run.LineBreakRules!.Punctuation.HasFlag(PdfCore.PdfPunctuationFit.EastAsianSymbols)) == NativeFontSlot.EastAsia;

            bool StartsWide(int runIndex, int index) {
                for (; runIndex < runs.Count; runIndex++, index = 0) {
                    if (runs[runIndex].InlineElement != null) return false;
                    if (index < runs[runIndex].Text.Length) return IsWide(runs[runIndex], index);
                }
                return false;
            }
        }

        private static bool ContainsNativeDoubleByteText(string? text) {
            if (text == null) return false;
            for (int index = 0; index < text.Length; index += NativeCharacterLength(text, index))
                if (text[index] >= '\u2E80' && IsNativeDoubleByte(text[index])) return true;
            return false;
        }

        private static int NativeLastCharacterStart(string text, int end) =>
            end > 1 && char.IsSurrogatePair(text, end - 2) ? end - 2 : end - 1;

        // The supplementary planes 2 and 3 hold ideographs only.
        private static bool IsNativeIdeographOrKana(int value) =>
            value is >= 0x20000 and <= 0x3FFFF ||
            value >= '\u2E80' && value <= '\u2FDF' || value is '\u3005' or '\u3007' || value >= '\u3041' && value <= '\u30FF' && value != '\u30FB' ||
            value >= '\u31F0' && value <= '\u31FF' || value >= '\u3400' && value <= '\u9FFF' || value >= '\uF900' && value <= '\uFAFF';
    }
}
