namespace OfficeIMO.Excel {
    /// <summary>
    /// Recognises the plain markup spreadsheet programs write in a stylesheet. It covers what the pull reader takes
    /// without checking: names, reserved names, the space between attributes, references, the XML declaration and text.
    /// </summary>
    internal static class StylesheetMarkup {
        internal static bool IsUsual(ReadOnlySpan<byte> xml) {
            if (xml.StartsWith(new byte[] { 0xEF, 0xBB, 0xBF })) xml = xml.Slice(3);
            if (xml.StartsWith("<?"u8) && !TrySkipDeclaration(ref xml)) return false;
            int position = 0;
            while (true) {
                // Stylesheets have no text; whitespace between elements is all that is expected.
                while (position < xml.Length && IsSpace(xml[position])) position++;
                if (position == xml.Length) return true;
                if (xml[position++] != (byte)'<') return false;
                bool isEnd = position < xml.Length && xml[position] == (byte)'/';
                if (isEnd) position++;
                int element = position;
                if (!SkipName(xml, ref position) || xml.Slice(element).StartsWith("xml"u8)) return false;
                while (true) {
                    int name = position;
                    while (position < xml.Length && IsSpace(xml[position])) position++;
                    if (position == xml.Length) return false;
                    if (xml[position] == (byte)'>') break;
                    if (isEnd) return false;
                    if (xml[position] == (byte)'/') {
                        position++;
                        break;
                    }
                    if (position == name) return false;
                    name = position;
                    if (!SkipName(xml, ref position)) return false;
                    bool isReserved = xml.Slice(name).StartsWith("xml"u8);
                    if (isReserved && !IsUsualDeclaration(xml.Slice(name, position - name), xml.Slice(position))) return false;
                    if (!SkipValue(xml, ref position)) return false;
                }
                if (position >= xml.Length || xml[position++] != (byte)'>') return false;
            }
        }

        private static bool TrySkipDeclaration(ref ReadOnlySpan<byte> xml) {
            ReadOnlySpan<byte> start = "<?xml version=\"1.0\" encoding=\"utf-8\""u8;
            if (xml.Length < start.Length) return false;
            for (int index = 0; index < start.Length; index++) {
                // Only the encoding name may be in either case.
                byte value = xml[index];
                if (index >= 30 && value is >= (byte)'A' and <= (byte)'Z') value |= 0x20;
                if (value != start[index]) return false;
            }
            xml = xml.Slice(start.Length);
            if (xml.StartsWith(" standalone=\"yes\""u8)) xml = xml.Slice(17);
            else if (xml.StartsWith(" standalone=\"no\""u8)) xml = xml.Slice(16);
            if (!xml.StartsWith("?>"u8)) return false;
            xml = xml.Slice(2);
            return true;
        }

        /// <summary>A namespace declaration that leaves the reserved prefixes and namespaces alone.</summary>
        private static bool IsUsualDeclaration(ReadOnlySpan<byte> name, ReadOnlySpan<byte> value) =>
            (name.SequenceEqual("xmlns"u8) || name.StartsWith("xmlns:"u8) && !name.StartsWith("xmlns:xml"u8))
            && value.Length > 2 && !value.Slice(2).StartsWith("http://www.w3.org/"u8);

        /// <summary>An ASCII name with at most one prefix.</summary>
        private static bool SkipName(ReadOnlySpan<byte> xml, ref int position) {
            bool atStart = true, prefixed = false;
            for (; position < xml.Length; position++) {
                byte value = xml[position];
                if ((uint)((value | 0x20) - 'a') <= 'z' - 'a' || value == (byte)'_') {
                    atStart = false;
                } else if (value == (byte)':') {
                    if (atStart || prefixed) return false;
                    atStart = prefixed = true;
                } else if ((uint)(value - '0') <= 9 || value is (byte)'-' or (byte)'.') {
                    if (atStart) return false;
                } else {
                    break;
                }
            }
            return !atStart;
        }

        private static bool SkipValue(ReadOnlySpan<byte> xml, ref int position) {
            if (position + 1 >= xml.Length || xml[position] != (byte)'=' || xml[position + 1] is not ((byte)'"' or (byte)'\'')) return false;
            byte quote = xml[position + 1];
            position += 2;
            ReadOnlySpan<byte> value = xml.Slice(position);
            int length = value.IndexOf(quote);
            if (length < 0) return false;
            position += length + 1;
            value = value.Slice(0, length);
            for (int next; (next = value.IndexOf((byte)'&')) >= 0;) {
                value = value.Slice(next);
                int reference = value.StartsWith("&quot;"u8) || value.StartsWith("&apos;"u8) ? 6
                    : value.StartsWith("&amp;"u8) ? 5
                    : value.StartsWith("&lt;"u8) || value.StartsWith("&gt;"u8) ? 4 : 0;
                if (reference == 0) return false;
                value = value.Slice(reference);
            }
            return true;
        }

        private static bool IsSpace(byte value) => value is (byte)' ' or (byte)'\n' or (byte)'\r' or (byte)'\t';
    }
}
