namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private static partial class DirectDataSetWorkbookWriter {
#if NET8_0_OR_GREATER
            private static readonly System.Buffers.SearchValues<char> XmlAttributeSpecialCharacters =
                System.Buffers.SearchValues.Create("&<>\"'\r");
#endif
            // A carriage return needs a character reference to survive XML end-of-line normalization.
            private const string XmlTextEscapes = "&<>\r";

            private static void AppendEscaped(StringBuilder builder, string value) {
                int escapeIndex = IndexOfXmlEscape(value);
                if (escapeIndex < 0) {
                    builder.Append(value);
                    return;
                }

                int start = 0;
                while (escapeIndex >= 0) {
                    if (escapeIndex > start) {
                        builder.Append(value, start, escapeIndex - start);
                    }

                    AppendEscapedCharacter(builder, value[escapeIndex]);
                    start = escapeIndex + 1;
                    escapeIndex = IndexOfXmlEscape(value, start);
                }

                if (start < value.Length) {
                    builder.Append(value, start, value.Length - start);
                }
            }

            private static void WriteEscaped(TextWriter writer, string value) {
                int escapeIndex = IndexOfXmlEscape(value);
                if (escapeIndex < 0) {
                    writer.Write(value);
                    return;
                }

                int start = 0;
                while (escapeIndex >= 0) {
                    if (escapeIndex > start) {
                        WriteSlice(writer, value, start, escapeIndex - start);
                    }

                    WriteEscapedCharacter(writer, value[escapeIndex]);
                    start = escapeIndex + 1;
                    escapeIndex = IndexOfXmlEscape(value, start);
                }

                if (start < value.Length) {
                    WriteSlice(writer, value, start, value.Length - start);
                }
            }

            /// <summary>
            /// Writes cell text without invalid controls, as an escaped XString. One search finds everything that XML or
            /// SpreadsheetML rewrites, so the text between two such characters is written as one piece.
            /// </summary>
            private static void WriteSanitizedEscaped(TextWriter writer, string value) {
                int start = 0;
                int index = Utilities.ExcelSanitizer.IndexOfRewrittenText(value, 0);
                while (index >= 0) {
                    char current = value[index];
                    if (IsXmlTextEscape(current)) {
                        if (index > start) WriteSlice(writer, value, start, index - start);
                        WriteEscapedTextCharacter(writer, current);
                        start = WriteClusteredEscapes(writer, value, index + 1);
                        index = start;
                    } else if (Utilities.ExcelSanitizer.IsPlainTextAt(value, index, out int length)) {
                        index += length;
                    } else {
                        // Removing a control or encoding a character changes the text after it, never the text before it.
                        if (index > start) WriteSlice(writer, value, start, index - start);
                        WriteEncodedText(writer, Utilities.ExcelSanitizer.EncodeXString(
                            Utilities.ExcelSanitizer.SanitizeString(value.Substring(index), int.MaxValue)));
                        return;
                    }
                    index = Utilities.ExcelSanitizer.IndexOfRewrittenText(value, index);
                }

                if (start == 0) writer.Write(value);
                else if (start < value.Length) WriteSlice(writer, value, start, value.Length - start);
            }

            // Markup puts escapes close together, where looking at each character is faster than starting a new search.
            private static int WriteClusteredEscapes(TextWriter writer, string value, int start) {
                int plainCharacters = 0;
                for (int index = start; index < value.Length; index++) {
                    char current = value[index];
                    if (!Utilities.ExcelSanitizer.MayBeRewritten(current)) {
                        if (++plainCharacters == 16) break;
                        continue;
                    }
                    if (!IsXmlTextEscape(current)) break;
                    if (index > start) WriteSlice(writer, value, start, index - start);
                    WriteEscapedTextCharacter(writer, current);
                    start = index + 1;
                    plainCharacters = 0;
                }
                return start;
            }

            private static void WriteEncodedText(TextWriter writer, string value) {
                int start = 0;
                for (int index = IndexOfXmlTextEscape(value, 0); index >= 0; index = IndexOfXmlTextEscape(value, start)) {
                    if (index > start) WriteSlice(writer, value, start, index - start);
                    WriteEscapedTextCharacter(writer, value[index]);
                    start = index + 1;
                }
                if (start < value.Length) WriteSlice(writer, value, start, value.Length - start);
            }

            private static void WriteSlice(TextWriter writer, string value, int startIndex, int length) {
#if NET6_0_OR_GREATER
                writer.Write(value.AsSpan(startIndex, length));
#else
                writer.Write(value.Substring(startIndex, length));
#endif
            }

            private static int IndexOfXmlEscape(string value, int startIndex = 0) {
#if NET8_0_OR_GREATER
                // After an escape, inspect nearby characters before starting
                // another vector search. Markup often puts escapes close together.
                if (startIndex > 0) {
                    int prefixEnd = startIndex + Math.Min(16, value.Length - startIndex);
                    for (; startIndex < prefixEnd; startIndex++) {
                        if (IsXmlEscape(value[startIndex])) return startIndex;
                    }
                }

                int relativeIndex = value.AsSpan(startIndex).IndexOfAny(XmlAttributeSpecialCharacters);
                return relativeIndex < 0 ? -1 : startIndex + relativeIndex;
#else
                for (int i = startIndex; i < value.Length; i++) {
                    if (IsXmlEscape(value[i])) {
                        return i;
                    }
                }

                return -1;
#endif
            }

            private static int IndexOfXmlTextEscape(string value, int startIndex) {
                int relativeIndex = value.AsSpan(startIndex).IndexOfAny(XmlTextEscapes.AsSpan());
                return relativeIndex < 0 ? -1 : startIndex + relativeIndex;
            }

            private static bool IsXmlEscape(char value)
                => value is '&' or '<' or '>' or '"' or '\'' or '\r';

            private static bool IsXmlTextEscape(char value)
                => value is '&' or '<' or '>' or '\r';

            private static bool NeedsPreserveSpace(string value) {
                return value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]));
            }

            private static void AppendEscapedCharacter(StringBuilder builder, char value) {
                switch (value) {
                    case '&':
                        builder.Append("&amp;");
                        break;
                    case '<':
                        builder.Append("&lt;");
                        break;
                    case '>':
                        builder.Append("&gt;");
                        break;
                    case '"':
                        builder.Append("&quot;");
                        break;
                    case '\'':
                        builder.Append("&apos;");
                        break;
                    case '\r':
                        builder.Append("&#xD;");
                        break;
                }
            }

            private static void WriteEscapedCharacter(TextWriter writer, char value) {
                switch (value) {
                    case '&':
                        writer.Write("&amp;");
                        break;
                    case '<':
                        writer.Write("&lt;");
                        break;
                    case '>':
                        writer.Write("&gt;");
                        break;
                    case '"':
                        writer.Write("&quot;");
                        break;
                    case '\'':
                        writer.Write("&apos;");
                        break;
                    case '\r':
                        writer.Write("&#xD;");
                        break;
                }
            }

            private static void WriteEscapedTextCharacter(TextWriter writer, char value) {
                switch (value) {
                    case '&':
                        writer.Write("&amp;");
                        break;
                    case '<':
                        writer.Write("&lt;");
                        break;
                    case '>':
                        writer.Write("&gt;");
                        break;
                    case '\r':
                        writer.Write("&#xD;");
                        break;
                }
            }
        }
    }
}
