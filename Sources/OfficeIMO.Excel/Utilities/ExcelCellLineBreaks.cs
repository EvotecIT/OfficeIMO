namespace OfficeIMO.Excel.Utilities {
    /// <summary>
    /// Where Excel ends a line inside a word of a wrapped cell: after every ASCII hyphen, also in dates, addresses and negative
    /// numbers, and after no other sign. A word without one is moved to the next line, and split where a whole line ends.
    /// </summary>
    internal static class ExcelCellLineBreaks {
        /// <summary>
        /// Whether a text holds signs inside its words, where the general line-break rules can differ from those of Excel. Text
        /// in scripts that write words without spaces follows the general rules.
        /// </summary>
        internal static bool HasOwnBreaks(string text) {
            bool sign = false;
            for (int index = 0; index < text.Length; index++) {
                char value = text[index];
                if (value is >= '\u0E00' and <= '\u17FF' or >= '\u2E80' and <= '\uFFEF') return false;
                sign |= index + 1 < text.Length && !char.IsLetterOrDigit(value) && !char.IsWhiteSpace(value) && !char.IsWhiteSpace(text[index + 1]);
            }
            return sign;
        }

        /// <summary>The positions in a word where a line can end.</summary>
        internal static IReadOnlyList<int> Find(string word, CancellationToken cancellationToken) {
            List<int>? breaks = null;
            for (int index = word.IndexOf('-'); index >= 0 && index + 1 < word.Length; index = word.IndexOf('-', index + 1)) {
                cancellationToken.ThrowIfCancellationRequested();
                (breaks ??= new List<int>()).Add(index + 1);
            }
            return breaks ?? (IReadOnlyList<int>)Array.Empty<int>();
        }
    }
}
