using System.Text;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    internal static partial class WordDocumentTraversal {
        private const int MaximumListMarkerLength = 4096;
        private const int MaximumDocumentListMarkerCharacters = 4 * 1024 * 1024;

        private static string BuildMarker(int level, int index, Dictionary<int, long> indices, Dictionary<int, WordNumberFormat?> formats, string? pattern, bool legalNumbering) {
            if (pattern == null) {
                string formatted = FormatNumber(index, EffectiveFormat(formats[level]));
                return formatted + ".";
            }

            if (pattern.Length > MaximumListMarkerLength) throw ListMarkerLengthExceeded();
            var marker = new StringBuilder(Math.Min(pattern.Length + 16, MaximumListMarkerLength));
            int consumed = 0;
            foreach (Match match in Regex.Matches(pattern, "%CurrentLevel|%([0-9]+)")) {
                Append(pattern.Substring(consumed, match.Index - consumed));
                if (match.Value == "%CurrentLevel") Append(FormatNumber(index, EffectiveFormat(formats[level])));
                else if (int.TryParse(match.Groups[1].Value, out int placeholderLevel) && placeholderLevel > 0) {
                    int lvl = placeholderLevel - 1;
                    int value = lvl == level ? index : indices.TryGetValue(lvl, out long val) ? checked((int)(val - 1)) : 0;
                    formats.TryGetValue(lvl, out WordNumberFormat? fmt);
                    Append(FormatNumber(value, EffectiveFormat(fmt)));
                } else Append(match.Value);
                consumed = match.Index + match.Length;
            }
            Append(pattern.Substring(consumed));
            return marker.ToString();

            WordNumberFormat? EffectiveFormat(WordNumberFormat? format) => EffectiveCounterFormat(format, legalNumbering);

            void Append(string value) {
                if (value.Length > MaximumListMarkerLength - marker.Length) throw ListMarkerLengthExceeded();
                marker.Append(value);
            }
        }

        // A level without a number format hides its counter, not the text its label has around it.
        private static bool HasLiteralLabel(string? pattern, int level) =>
            pattern != null && !string.IsNullOrWhiteSpace(pattern.Replace("%CurrentLevel", string.Empty)
                .Replace("%" + (level + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), string.Empty));

        // Word leaves out the whole label, its literal text included, when it refers to a level below its own.
        private static bool ReferencesDeeperLevel(string? pattern, int level) =>
            pattern != null && pattern.IndexOf('%') >= 0 && Regex.Matches(pattern, "%([0-9]+)").Cast<Match>()
                .Any(match => int.TryParse(match.Groups[1].Value, out int number) && number > level + 1 && number <= 9);

        // Legal numbering preserves decimal padding and hidden counters.
        internal static WordNumberFormat? EffectiveCounterFormat(WordNumberFormat? format, bool legalNumbering) =>
            legalNumbering && format != WordNumberFormat.DecimalZero && format != WordNumberFormat.None
                ? WordNumberFormat.Decimal : format;

        internal static bool FitsSingleCounter(int index, WordNumberFormat? format, string pattern, int placeholderLength) {
            if (pattern.Length > MaximumListMarkerLength) return false;
            try {
                return FormatNumber(index, format).Length <= MaximumListMarkerLength - (pattern.Length - placeholderLength);
            } catch (InvalidDataException) {
                // A Roman numeral can exceed the limit even without the surrounding text.
                return false;
            }
        }

        private static InvalidDataException ListMarkerLengthExceeded() =>
            new("Word list marker exceeds the supported length of 4096 characters.");

        internal static string FormatNumber(int number, WordNumberFormat? format) {
            if (format == WordNumberFormat.None) return string.Empty;
            if (format == WordNumberFormat.DecimalZero && number >= 1 && number <= 9) {
                return number.ToString("D2", System.Globalization.CultureInfo.InvariantCulture);
            }
            if (format == WordNumberFormat.DecimalEnclosedCircle && number is >= 1 and <= 20) {
                return ((char)('\u2460' + number - 1)).ToString();
            }
            if (format == WordNumberFormat.LowerRoman) {
                return ToRoman(number).ToLowerInvariant();
            }
            if (format == WordNumberFormat.UpperRoman) {
                return ToRoman(number);
            }
            if (format == WordNumberFormat.LowerLetter) {
                return ToAlphabeticSequence(number, uppercase: false);
            }
            if (format == WordNumberFormat.UpperLetter) {
                return ToAlphabeticSequence(number, uppercase: true);
            }
            return number.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        private static string ToAlphabeticSequence(int number, bool uppercase) {
            if (number <= 0) {
                return number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }

            char baseCharacter = uppercase ? 'A' : 'a';
            StringBuilder sb = new();
            while (number > 0) {
                number--;
                sb.Insert(0, (char)(baseCharacter + (number % 26)));
                number /= 26;
            }

            return sb.ToString();
        }

        private static string ToRoman(int number) {
            if (number <= 0) {
                return number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }

            (int Value, string Symbol)[] map = new (int, string)[] {
                (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"),
                (100, "C"), (90, "XC"), (50, "L"), (40, "XL"),
                (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")
            };

            int remaining = number;
            int length = 0;
            foreach (var (value, symbol) in map) {
                length += (remaining / value) * symbol.Length;
                remaining %= value;
            }
            if (length > MaximumListMarkerLength) throw ListMarkerLengthExceeded();

            StringBuilder sb = new(length);
            foreach ((int value, string symbol) in map) {
                while (number >= value) {
                    sb.Append(symbol);
                    number -= value;
                }
            }

            return sb.ToString();
        }
    }
}
