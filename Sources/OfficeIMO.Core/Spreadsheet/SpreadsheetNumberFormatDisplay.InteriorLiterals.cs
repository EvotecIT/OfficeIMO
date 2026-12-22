using System.Globalization;
using System.Text;

namespace OfficeIMO.Spreadsheet {
    internal static partial class SpreadsheetNumberFormatDisplay {
        /// <summary>
        /// Literal text between two digit placeholders, such as the hyphens of 000-00-0000, with the number of digits
        /// between it and the decimal point.
        /// </summary>
        private readonly struct InteriorLiteral {
            internal InteriorLiteral(string text, bool afterDecimal, int digits) {
                Text = text;
                AfterDecimal = afterDecimal;
                Digits = digits;
            }

            internal string Text { get; }
            internal bool AfterDecimal { get; }
            internal int Digits { get; }
        }

        /// <summary>Finds the literals between the digit placeholders of a section without decorations; null when it has none.</summary>
        private static List<InteriorLiteral>? FindInteriorLiterals(string formatCode) {
            int first = FindFirstNumericPlaceholder(formatCode), last = FindLastNumericPlaceholder(formatCode);
            if (first < 0) return null;
            List<InteriorLiteral>? found = null;
            var pending = new StringBuilder();
            bool afterDecimal = false;
            int digits = 0, integerDigits = 0;
            for (int index = first; index <= last; index++) {
                char token = formatCode[index];
                if (token == LiteralPunctuationMarker && index < last) {
                    pending.Append(formatCode[++index]);
                    continue;
                }
                bool placeholder = IsNumericPlaceholder(token), point = token == '.' && !afterDecimal;
                if (!placeholder && !point) {
                    // A slash belongs to a fraction, and commas group or scale.
                    if (token == '/') return null;
                    if (token is not ',' and not '.') pending.Append(token);
                    continue;
                }
                if (pending.Length > 0) {
                    (found ??= new List<InteriorLiteral>()).Add(new InteriorLiteral(pending.ToString(), afterDecimal, digits));
                    pending.Clear();
                }
                if (placeholder) {
                    digits++;
                    if (!afterDecimal) integerDigits = digits;
                } else {
                    afterDecimal = true;
                    digits = 0;
                }
            }
            for (int index = 0; index < (found?.Count ?? 0); index++) {
                InteriorLiteral literal = found![index];
                if (!literal.AfterDecimal) found[index] = new InteriorLiteral(literal.Text, false, integerDigits - literal.Digits);
            }
            return found;
        }

        /// <summary>
        /// Puts the literals back between the digits. Digits fill the placeholders from the decimal point outwards, so a
        /// literal left of every digit still shows in front of them.
        /// </summary>
        private static string InsertInteriorLiterals(string text, List<InteriorLiteral>? literals, NumberFormatInfo numberFormat) {
            if (literals == null) return text;
            int start = text.StartsWith(numberFormat.NegativeSign, StringComparison.Ordinal) ? numberFormat.NegativeSign.Length : 0;
            int point = text.IndexOf(numberFormat.NumberDecimalSeparator, StringComparison.Ordinal);
            int integerEnd = point < 0 ? text.Length : point;
            int fractionStart = point < 0 ? text.Length : point + numberFormat.NumberDecimalSeparator.Length;
            string number = text;
            // Working from the right keeps the positions further left.
            for (int index = literals.Count - 1; index >= 0; index--) {
                InteriorLiteral literal = literals[index];
                int position;
                if (literal.AfterDecimal) {
                    position = Math.Min(fractionStart + literal.Digits, number.Length);
                } else {
                    position = integerEnd;
                    for (int digits = literal.Digits; digits > 0 && position > start;)
                        if (char.IsDigit(number[--position])) digits--;
                }
                text = text.Insert(position, literal.Text);
            }
            return text;
        }
    }
}
