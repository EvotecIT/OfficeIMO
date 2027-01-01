namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static void AddUnsupportedHeaderFooterFormatting(ExcelSheet.ExcelHeaderFooterInfo headerFooter, string sheetName, ref int count, List<string> details) {
            foreach (var section in EnumerateHeaderFooterSections(headerFooter)) {
                if (GetUnsupportedHeaderFooterFormatting(section.Text) is not string reason) continue;
                count++;
                details.Add($"{sheetName} {section.Location}: {reason} is simplified by the first-party PDF header/footer writer.");
            }
        }

        private static IEnumerable<(string Location, string Text)> EnumerateHeaderFooterSections(ExcelSheet.ExcelHeaderFooterInfo headerFooter) {
            yield return ("header left", headerFooter.HeaderLeft);
            yield return ("header center", headerFooter.HeaderCenter);
            yield return ("header right", headerFooter.HeaderRight);
            yield return ("footer left", headerFooter.FooterLeft);
            yield return ("footer center", headerFooter.FooterCenter);
            yield return ("footer right", headerFooter.FooterRight);
            yield return ("first header left", headerFooter.FirstHeaderLeft);
            yield return ("first header center", headerFooter.FirstHeaderCenter);
            yield return ("first header right", headerFooter.FirstHeaderRight);
            yield return ("first footer left", headerFooter.FirstFooterLeft);
            yield return ("first footer center", headerFooter.FirstFooterCenter);
            yield return ("first footer right", headerFooter.FirstFooterRight);
            yield return ("even header left", headerFooter.EvenHeaderLeft);
            yield return ("even header center", headerFooter.EvenHeaderCenter);
            yield return ("even header right", headerFooter.EvenHeaderRight);
            yield return ("even footer left", headerFooter.EvenFooterLeft);
            yield return ("even footer center", headerFooter.EvenFooterCenter);
            yield return ("even footer right", headerFooter.EvenFooterRight);
        }

        /// <summary>The first formatting in a section that the PDF leaves out or replaces; null when it draws all of it.</summary>
        private static string? GetUnsupportedHeaderFooterFormatting(string text) {
            for (int i = 0; i + 1 < text.Length; i++) {
                if (text[i] != '&') continue;
                char token = text[++i];
                if (token == 'K') {
                    // A theme color is a number and a tint instead of six hexadecimal digits.
                    if (!TryReadHeaderFooterColorToken(text, ref i)) return "theme or malformed color formatting";
                } else if (token == '"') {
                    if (!TryReadHeaderFooterFontToken(text, ref i, out string font)) return "malformed font formatting";
                    if (!IsSupportedPdfFontToken(font)) return "unsupported font formatting";
                } else if (char.IsDigit(token) && !TryReadHeaderFooterFontSizeToken(text, token, ref i, out _)) {
                    return "malformed font-size formatting";
                }
            }

            return null;
        }

        private static bool TryReadHeaderFooterColorToken(string text, ref int index) {
            int start = index + 1;
            int length = 0;
            while (start + length < text.Length && length < 6 && IsHeaderFooterHexDigit(text[start + length])) {
                length++;
            }

            if (length != 6) {
                return false;
            }

            index = start + length - 1;
            return true;
        }

        private static bool TryReadHeaderFooterFontToken(string text, ref int index, out string token) {
            token = string.Empty;
            int closingQuote = text.IndexOf('"', index + 1);
            if (closingQuote < 0) {
                return false;
            }

            token = text.Substring(index + 1, closingQuote - index - 1);
            index = closingQuote;
            return true;
        }

        private static bool TryReadHeaderFooterFontSizeToken(string text, char firstDigit, ref int index, out double fontSize) {
            var builder = new System.Text.StringBuilder();
            builder.Append(firstDigit);
            while (index + 1 < text.Length && char.IsDigit(text[index + 1])) {
                index++;
                builder.Append(text[index]);
            }

            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(builder.ToString(), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out fontSize)
                   && fontSize > 0D;
        }

        private static bool IsSupportedPdfFontToken(string token) {
            string family = token.Split(new[] { ',' }, 2)[0].Trim();
            // A hyphen stands for the font of the workbook.
            return family == "-" || IsSupportedPdfFontFamily(NormalizePdfFontFamily(family));
        }

        private static string NormalizePdfFontFamily(string fontFamily) {
            var builder = new System.Text.StringBuilder(fontFamily.Length);
            foreach (char ch in fontFamily.Trim(' ', '\t', '"', '\'')) {
                if (char.IsLetterOrDigit(ch)) {
                    builder.Append(char.ToLowerInvariant(ch));
                }
            }

            return builder.ToString();
        }

        private static bool IsSupportedPdfFontFamily(string normalizedFamily) {
            switch (normalizedFamily) {
                case "timesnewroman":
                case "times":
                case "timesroman":
                case "georgia":
                case "cambria":
                case "serif":
                case "couriernew":
                case "courier":
                case "consolas":
                case "lucidaconsole":
                case "monospace":
                case "monaco":
                case "arial":
                case "helvetica":
                case "calibri":
                case "aptos":
                case "segoeui":
                case "tahoma":
                case "verdana":
                case "sans":
                case "sansserif":
                    return true;
                default:
                    return false;
            }
        }

        private static bool IsHeaderFooterHexDigit(char value) {
            return (value >= '0' && value <= '9')
                   || (value >= 'a' && value <= 'f')
                   || (value >= 'A' && value <= 'F');
        }
    }
}
