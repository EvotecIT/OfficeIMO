using System.Globalization;
using OfficeIMO.Pdf.Filters;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfAConverter {
    // The smallest nonzero magnitude PDF/A-2 and PDF/A-3 allow for a real number.
    private const double SmallestReal = 1.175e-38;

    /// <summary>
    /// PDF/A requires hexadecimal strings in content to have an even number of digits, and real numbers not to be closer to zero
    /// than 1.175e-38. PDF defines the missing digit as 0, and such a number draws as 0, so both are written out.
    /// </summary>
    private void RepairContentTokens(IReadOnlyList<PdfStream> streams, string content, List<(int Start, int End)> inlineImages, string location, PdfObject owner) {
        if (!_painted) return;
        StringBuilder? repaired = null;
        int copied = 0;
        int nextImage = 0;
        int index = 0;
        while (index < content.Length) {
            if (nextImage < inlineImages.Count && index >= inlineImages[nextImage].Start) {
                index = Math.Max(index, inlineImages[nextImage++].End);
                continue;
            }
            char current = content[index];
            if (current == '%') {
                while (index < content.Length && content[index] is not ('\r' or '\n')) index++;
            } else if (current == '(') {
                index = SkipLiteralString(content, index);
            } else if (current == '<') {
                if (index + 1 < content.Length && content[index + 1] == '<') {
                    index += 2;
                    continue;
                }
                int close = content.IndexOf('>', index);
                if (close < 0) return;
                int digits = 0;
                for (int at = index + 1; at < close; at++) {
                    if (IsHexDigit(content[at])) digits++;
                    else if (content[at] is not (' ' or '\t' or '\r' or '\n' or '\f' or '\0')) {
                        AddViolation(PdfAConversionRefusalReason.ContentNotCompliant, location,
                            "The content has a hexadecimal string with characters that are not hexadecimal digits, which PDF/A forbids and viewers read differently.", owner);
                        return;
                    }
                }
                if (digits % 2 != 0) Replace(close, 0, "0");
                index = close + 1;
            } else if (current is >= '0' and <= '9' or '.' or '-' or '+') {
                int start = index;
                while (index < content.Length && content[index] is >= '0' and <= '9' or '.' or '-' or '+') index++;
                // Only a number with some 38 zeros after its decimal point can be this small.
                if (_part == 4 || index - start <= 38) continue;
                string number = content.Substring(start, index - start);
                if (double.TryParse(number, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) && IsBelowSmallestReal(value)) Replace(start, number.Length, "0");
            } else if (IsRegularCharacter(current)) {
                // Digits inside names and operators are not numbers.
                while (index < content.Length && IsRegularCharacter(content[index])) index++;
            } else if (current == '/') {
                index++;
                while (index < content.Length && IsRegularCharacter(content[index])) index++;
            } else {
                index++;
            }
        }
        if (repaired is null || !Change(PdfAConversionChangeKind.StreamReencoded, location,
                "Rewrote numbers and hexadecimal strings of the content in the form PDF/A requires; their values are unchanged.", owner)) return;
        repaired.Append(content, copied, content.Length - copied);
        byte[] data = PdfFlateEncoder.Compress(PdfEncoding.Latin1GetBytes(repaired.ToString()), _cancellationToken);
        if (streams.Count == 1) {
            streams[0].Dictionary.Items.Remove("DecodeParms");
            ReplaceStreamData(streams[0], ObjectNumberOf(streams[0]), data, new PdfName("FlateDecode"));
        } else if (owner is PdfDictionary page) {
            var dictionary = new PdfDictionary();
            dictionary.Items["Filter"] = new PdfName("FlateDecode");
            page.Items["Contents"] = AddObject(new PdfStream(dictionary, data));
        }

        void Replace(int start, int length, string replacement) {
            repaired ??= new StringBuilder(content.Length + 16);
            repaired.Append(content, copied, start - copied).Append(replacement);
            copied = start + length;
        }
    }

    private static bool IsBelowSmallestReal(double value) => value != 0D && Math.Abs(value) < SmallestReal;

    private static bool IsHexDigit(char value) => value is >= '0' and <= '9' or >= 'A' and <= 'F' or >= 'a' and <= 'f';

    private static bool IsRegularCharacter(char value) =>
        value is not ('\0' or '\t' or '\n' or '\f' or '\r' or ' ' or '(' or ')' or '<' or '>' or '[' or ']' or '{' or '}' or '/' or '%');

    private static int SkipLiteralString(string content, int index) {
        int depth = 0;
        while (index < content.Length) {
            char current = content[index++];
            if (current == '\\') index++;
            else if (current == '(') depth++;
            else if (current == ')' && --depth == 0) break;
        }
        return index;
    }

    /// <summary>Replaces numbers too close to zero for PDF/A-2 and PDF/A-3 in an array or dictionary; they are drawn as 0.</summary>
    private void RepairSmallNumbers(PdfObject container, string location) {
        if (container is PdfArray array) {
            for (int index = 0; index < array.Items.Count; index++) {
                if (array.Items[index] is PdfNumber number && IsBelowSmallestReal(number.Value) && ChangeSmallNumber(location, container)) array.Items[index] = new PdfNumber(0D);
            }
        } else if (container is PdfDictionary dictionary) {
            List<string>? small = null;
            foreach (KeyValuePair<string, PdfObject> entry in dictionary.Items) {
                if (entry.Value is PdfNumber number && IsBelowSmallestReal(number.Value)) (small ??= new List<string>()).Add(entry.Key);
            }
            if (small is null) return;
            foreach (string key in small) {
                if (ChangeSmallNumber(location, container)) dictionary.Items[key] = new PdfNumber(0D);
            }
        }
    }

    private bool ChangeSmallNumber(string location, PdfObject owner) =>
        Change(PdfAConversionChangeKind.StructureUpdated, location, "Wrote a number closer to zero than PDF/A allows as 0.", owner);
}
