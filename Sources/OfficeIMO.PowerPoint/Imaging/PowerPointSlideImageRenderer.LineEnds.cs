using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.PowerPoint;

internal static partial class PowerPointSlideImageRenderer {
    private enum EastAsianLineRules {
        None,
        Chinese,
        Japanese
    }

    /// <summary>The line rules of a paragraph, which follow the languages its text is marked with.</summary>
    private static Func<string, CancellationToken, IReadOnlyList<int>> ResolveWordBreaks(PowerPointTextBox textBox, PowerPointParagraph paragraph) {
        EastAsianLineRules rules = PowerPointEffectiveRunStyleResolver.ResolveParagraphAttribute(paragraph, textBox, "eaLnBrk") is "0" or "false"
            ? EastAsianLineRules.None : ResolveLineRules(textBox, paragraph);
        return (word, cancellationToken) => FindWordBreaks(word, rules, cancellationToken);
    }

    /// <summary>
    /// Whether commas and full stops of a Japanese or Chinese paragraph hang over the end of a line. PowerPoint itself varies here from one
    /// export to the next, and only never lets them hang where the paragraph turns that off.
    /// </summary>
    private static bool HangsPunctuation(PowerPointTextBox textBox, PowerPointParagraph paragraph) =>
        PowerPointEffectiveRunStyleResolver.ResolveParagraphAttribute(paragraph, textBox, "hangingPunct") is not ("0" or "false")
            && ResolveLineRules(textBox, paragraph) != EastAsianLineRules.None;

    private static EastAsianLineRules ResolveLineRules(PowerPointTextBox textBox, PowerPointParagraph paragraph) {
        EastAsianLineRules rules = EastAsianLineRules.None;
        if (paragraph.ShownInlineNodes.Any(inline => HasEastAsianLetters(inline.Text))) {
            foreach (PowerPointParagraphInline inline in paragraph.ShownInlineNodes) {
                if (inline.Run == null) continue;
                foreach (string name in new[] { "lang", "altLang" }) {
                    string language = PowerPointEffectiveRunStyleResolver.ResolveRunAttribute(inline.Run, paragraph, textBox, name) ?? string.Empty;
                    if (language.StartsWith("ja", StringComparison.OrdinalIgnoreCase)) rules = EastAsianLineRules.Japanese;
                    else if (rules == EastAsianLineRules.None && language.StartsWith("zh", StringComparison.OrdinalIgnoreCase)) rules = EastAsianLineRules.Chinese;
                }
            }
        }
        return rules;
    }

    /// <summary>
    /// Where PowerPoint can end a line inside a word: after every hyphen, en dash and em dash, next to East Asian letters and between
    /// Southeast Asian words. Slashes and the punctuation of web addresses do not end a line. Only text marked as Japanese or Chinese
    /// keeps punctuation off the start of a line and opening brackets off its end.
    /// </summary>
    private static IReadOnlyList<int> FindWordBreaks(string word, EastAsianLineRules rules, CancellationToken cancellationToken) {
        bool plain = true;
        for (int i = 0; i < word.Length && plain; i++) plain = word[i] < '\u0300' || word[i] is '\u2013' or '\u2014' or '\u2019';
        var breaks = new List<int>();
        int[]? elements = plain ? null : StringInfo.ParseCombiningCharacters(word);
        HashSet<int>? unicode = null;
        bool wideBefore = false;
        for (int index = 0; index < (elements?.Length ?? word.Length); index++) {
            cancellationToken.ThrowIfCancellationRequested();
            int start = elements?[index] ?? index;
            bool wide = elements != null && OfficeUnicodeTextData.IsEastAsianWide(char.IsSurrogatePair(word, start) ? char.ConvertToUtf32(word, start) : word[start]);
            if (start > 0) {
                char before = word[start - 1];
                if (before is '-' or '\u2010' or '\u2013' or '\u2014') breaks.Add(start);
                else if (wide || wideBefore) {
                    // Chinese has no rule for the small and repeating letters of Japanese.
                    if (rules == EastAsianLineRules.None || Unicode().Contains(start)
                        || rules == EastAsianLineRules.Chinese && char.IsLetter(before) && char.IsLetter(word[start])) breaks.Add(start);
                } else if (elements != null && word[start] >= '\u0E00' && (char.IsLetter(before) || char.IsSurrogate(before) || CharUnicodeInfo.GetUnicodeCategory(before) is UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark)
                    && Unicode().Contains(start)) breaks.Add(start);
            }
            wideBefore = wide;
        }
        return breaks;

        HashSet<int> Unicode() => unicode ??= new HashSet<int>(OfficeTextLineBreaks.GetBreakPositions(word, true, cancellationToken));
    }

    /// <summary>Takes soft hyphens out of the runs. They only show, as a hyphen, where a line ends at one.</summary>
    private static OfficeRichTextHyphenation? TakeSoftHyphens(List<OfficeRichTextRun> runs) {
        const char SoftHyphen = '\u00AD';
        List<int>? points = null;
        int position = 0;
        for (int i = 0; i < runs.Count; i++) {
            string text = runs[i].Text;
            if (text.IndexOf(SoftHyphen) >= 0) {
                points ??= new List<int>();
                int kept = 0;
                foreach (char value in text) {
                    if (value != SoftHyphen) kept++;
                    else if (position + kept > 0 && (points.Count == 0 || points[points.Count - 1] != position + kept)) points.Add(position + kept);
                }
                text = text.Replace("\u00AD", string.Empty);
                runs[i] = CopyRun(runs[i], text, runs[i].FontSizePoints, runs[i].Color, keepsHighlight: true);
            }
            position += text.Length;
        }
        return points == null ? null : OfficeRichTextHyphenation.At(points.ToArray());
    }
}
