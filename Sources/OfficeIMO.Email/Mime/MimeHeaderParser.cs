
namespace OfficeIMO.Email;

internal static class MimeHeaderParser {
    internal const string DuplicateSingletonHeaderDiagnosticCode = "EMAIL_MIME_SINGLETON_HEADER_DUPLICATE";
    internal const string InvalidUtf8HeaderDiagnosticCode = "EMAIL_MIME_HEADER_UTF8_INVALID";
    internal const string LegacyCharsetHeaderDiagnosticCode = "EMAIL_MIME_HEADER_CHARSET_FALLBACK";
    internal const string EncodedWordInStructuredHeaderDiagnosticCode = "EMAIL_MIME_STRUCTURED_HEADER_ENCODED_WORD";
    internal const string InvalidFieldNameDiagnosticCode = "EMAIL_MIME_HEADER_FIELD_NAME_INVALID";
    private static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);
    private static readonly char[] LineBreaks = { '\r', '\n' };
    private static readonly string[] SingletonContentHeaders = {
        "Content-Type",
        "Content-Transfer-Encoding",
        "Content-Disposition",
        "Content-ID",
        "Content-Location",
        "Snapshot-Content-Location"
    };

    /// <summary>Reads a bounded top-level RFC message envelope without decoding body or attachment content.</summary>
    internal static EmailDocument ReadEnvelope(Stream input, EmailLoadOptions options,
        IList<EmailDiagnostic> diagnostics, CancellationToken cancellationToken) {
        const string location = "message";
        // A UTF-8 BOM and a CRLF separator can sit outside the configured header byte count.
        long captureLimit = (long)options.MaxHeaderBytes + 7;
        using var captured = new MemoryStream();
        var buffer = new byte[1024];
        int scanStart = 0;
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int allowed = (int)Math.Min(buffer.Length, captureLimit - captured.Length);
            if (allowed == 0)
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderBytes),
                    options.MaxHeaderBytes + 1L, options.MaxHeaderBytes);
            int read = input.Read(buffer, 0, allowed);
            if (read == 0) break;
            captured.Write(buffer, 0, read);
            int length = checked((int)captured.Length);
            byte[] bytes = captured.GetBuffer();
            int offset = SkipUtf8Bom(bytes, 0, length);
            int end = FindHeaderEnd(bytes, offset, length, out int separatorLength, scanStart);
            if (separatorLength != 0) {
                captured.SetLength(end + separatorLength);
                break;
            }
            scanStart = Math.Max(0, length - 3);
        }

        var headers = new List<EmailHeader>();
        Parse(captured.GetBuffer(), 0, checked((int)captured.Length), options, headers, diagnostics, location);
        if (headers.Count == 0) throw new InvalidDataException("The indexed payload has no RFC message headers.");
        var document = new EmailDocument { Format = EmailFileFormat.Eml, OutlookItemKind = OutlookItemKind.Message };
        MimeParser.PopulateEnvelope(document, headers, diagnostics, location, includeRecipients: false);
        MimeMessageMetadataProjection.Apply(document, headers);
        return document;
    }

    // Mailers in Japanese, Chinese, Korean and Cyrillic locales put raw Shift-JIS, GBK or KOI8-R bytes in headers.
    // Decode such a block with the first charset the message declares for its text (its own Content-Type, or the
    // first text part of a multipart message), provided the charset keeps ASCII intact and accepts every byte.
    private static bool TryDecodeWithDeclaredCharset(byte[] data, int offset, int count, int end, out string block, out string? charset) {
        block = string.Empty;
        charset = null;
        int window = Math.Min(end - offset, count + DeclaredCharsetSearchBytes);
        string? declared = FindTextCharset(Latin1(data, offset, window));
        if (declared == null) return false;
        charset = MimeTextCodec.NormalizeCharset(declared);
        if (charset is "utf-8" or "utf8") return false;
        try {
            Encoding encoding = MimeTextCodec.ResolveStrictEncoding(charset);
            if (encoding.GetString(AsciiProbe) != "Az:\r\n") return false;
            block = encoding.GetString(data, offset, count);
            return true;
        } catch (Exception exception) when (exception is DecoderFallbackException
                                            || exception is ArgumentException
                                            || exception is NotSupportedException) {
            return false;
        }
    }

    private const int DeclaredCharsetSearchBytes = 64 * 1024;

    private static string Latin1(byte[] data, int offset, int count) {
        var characters = new char[count];
        for (int index = 0; index < count; index++) characters[index] = (char)data[offset + index];
        return new string(characters);
    }

    private static readonly byte[] AsciiProbe = { (byte)'A', (byte)'z', (byte)':', (byte)'\r', (byte)'\n' };

    // The first inline text/* part wins. The search walks the MIME structure: the message header, then each body part's
    // own header block found by its boundary, so body text, multipart containers and attachments never supply it.
    // Parameters are parsed like any other Content-Type, so a charset inside a quoted name is not mistaken for one.
    private static string? FindTextCharset(string message) => FindTextCharset(message, 0, message.Length, 0);

    private const int MaxCharsetSearchDepth = 8;

    private static string? FindTextCharset(string text, int start, int end, int depth) {
        int headerEnd = FindBlankLine(text, start, end, out int bodyStart);
        if (headerEnd < 0) headerEnd = bodyStart = end;
        string? contentTypeValue = null;
        string? dispositionValue = null;
        foreach (KeyValuePair<string, string> header in ReadPartHeaders(text, start, headerEnd)) {
            if (header.Key.Equals("Content-Type", StringComparison.OrdinalIgnoreCase)) contentTypeValue ??= header.Value;
            else if (header.Key.Equals("Content-Disposition", StringComparison.OrdinalIgnoreCase)) dispositionValue ??= header.Value;
        }
        if (contentTypeValue == null) return null;

        var ignored = new List<EmailDiagnostic>();
        MimeValue contentType = MimeValueParser.Parse(contentTypeValue, string.Empty, ignored, string.Empty);
        // An attachment, text or multipart alike, carries someone else's content.
        MimeValue disposition = MimeValueParser.Parse(dispositionValue, "inline", ignored, string.Empty);
        if (disposition.Value.Equals("attachment", StringComparison.OrdinalIgnoreCase)) return null;
        if (contentType.Value.StartsWith("text/", StringComparison.OrdinalIgnoreCase)) {
            string? charset = contentType.GetParameter("charset");
            return string.IsNullOrWhiteSpace(charset) ? null : charset;
        }

        string? boundary = contentType.GetParameter("boundary");
        if (!contentType.Value.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase) ||
            string.IsNullOrEmpty(boundary) || depth >= MaxCharsetSearchDepth) return null;
        string delimiter = "--" + boundary;
        int partStart = -1;
        int position = bodyStart;
        while (position < end) {
            int lineEnd = text.IndexOf('\n', position, end - position);
            int next = lineEnd < 0 ? end : lineEnd + 1;
            int contentEnd = lineEnd < 0 ? end : lineEnd > position && text[lineEnd - 1] == '\r' ? lineEnd - 1 : lineEnd;
            if (IsBoundaryLine(text, position, contentEnd, delimiter, out bool closing)) {
                if (partStart >= 0) {
                    string? charset = FindTextCharset(text, partStart, position, depth + 1);
                    if (charset != null) return charset;
                }
                if (closing) return null;
                partStart = next;
            }
            position = next;
        }
        // The search window can end inside a part; its header block may still be complete.
        return partStart >= 0 && partStart < end ? FindTextCharset(text, partStart, end, depth + 1) : null;
    }

    // RFC 2046 section 5.1.1: the delimiter, an optional closing "--", then only transport padding up to the line end.
    private static bool IsBoundaryLine(string text, int start, int end, string delimiter, out bool closing) {
        closing = false;
        if (end - start < delimiter.Length || string.CompareOrdinal(text, start, delimiter, 0, delimiter.Length) != 0) return false;
        int position = start + delimiter.Length;
        if (end - position >= 2 && text[position] == '-' && text[position + 1] == '-') {
            closing = true;
            position += 2;
        }
        for (; position < end; position++) if (text[position] != ' ' && text[position] != '\t') return false;
        return true;
    }

    private static int FindBlankLine(string text, int start, int end, out int bodyStart) {
        int position = start;
        while (position < end) {
            int lineEnd = text.IndexOf('\n', position, end - position);
            if (lineEnd < 0) break;
            int contentEnd = lineEnd > position && text[lineEnd - 1] == '\r' ? lineEnd - 1 : lineEnd;
            if (contentEnd == position) {
                bodyStart = lineEnd + 1;
                return position;
            }
            position = lineEnd + 1;
        }
        bodyStart = end;
        return -1;
    }

    private static IEnumerable<KeyValuePair<string, string>> ReadPartHeaders(string text, int start, int end) {
        string? name = null;
        var value = new StringBuilder();
        foreach (string line in text.Substring(start, end - start).Split('\n')) {
            string content = line.TrimEnd('\r');
            if (content.Length > 0 && (content[0] == ' ' || content[0] == '\t')) {
                if (name != null) value.Append(content);
                continue;
            }
            if (name != null) yield return new KeyValuePair<string, string>(name, value.ToString());
            name = null;
            value.Clear();
            int colon = content.IndexOf(':');
            if (colon <= 0) continue;
            name = content.Substring(0, colon).Trim();
            value.Append(content, colon + 1, content.Length - colon - 1);
        }
        if (name != null) yield return new KeyValuePair<string, string>(name, value.ToString());
    }

    internal static int Parse(byte[] data, int offset, int count, EmailLoadOptions options,
        IList<EmailHeader> headers, IList<EmailDiagnostic> diagnostics, string location) {
        int end = offset + count;
        offset = SkipUtf8Bom(data, offset, end);
        int headerEnd = FindHeaderEnd(data, offset, end, out int separatorLength);
        int headerBytes = headerEnd - offset;
        if (headerBytes > options.MaxHeaderBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderBytes), headerBytes, options.MaxHeaderBytes);
        }

        string block;
        try {
            block = StrictUtf8.GetString(data, offset, headerBytes);
        } catch (DecoderFallbackException) {
            if (TryDecodeWithDeclaredCharset(data, offset, headerBytes, end, out block, out string? charset)) {
                diagnostics.Add(new EmailDiagnostic(
                    LegacyCharsetHeaderDiagnosticCode,
                    string.Concat("A MIME header block contains raw 8-bit text that is not UTF-8; it was decoded with the message charset ",
                        charset, "."),
                    OfficeDiagnosticSeverity.Warning,
                    location));
            } else {
                diagnostics.Add(new EmailDiagnostic(
                    InvalidUtf8HeaderDiagnosticCode,
                    "A MIME header block contains an invalid UTF-8 byte sequence.",
                    OfficeDiagnosticSeverity.Warning,
                    location));
                block = Encoding.UTF8.GetString(data, offset, headerBytes);
            }
        }
        string? currentName = null;
        string currentValue = string.Empty;
        // Only a folded value is put together from several lines.
        StringBuilder? foldedValue = null;
        int malformedIndex = 0;

        void Flush() {
            if (currentName == null) return;
            if (headers.Count >= options.MaxHeaderCount) {
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderCount), headers.Count + 1, options.MaxHeaderCount);
            }
            string rawValue = foldedValue is { Length: > 0 } ? foldedValue.ToString().Trim() : currentValue;
            if (MimeTextCodec.ContainsEncodedWord(rawValue) && IsSingletonContentHeader(currentName)) {
                diagnostics.Add(new EmailDiagnostic(
                    EncodedWordInStructuredHeaderDiagnosticCode,
                    string.Concat("Structured MIME header '", currentName,
                        "' contains an RFC 2047 encoded word, which is not valid in this field."),
                    OfficeDiagnosticSeverity.Warning,
                    location));
            }
            headers.Add(new EmailHeader(currentName, MimeTextCodec.DecodeHeader(rawValue, diagnostics, location), rawValue));
            currentName = null;
            foldedValue?.Clear();
        }

        for (int position = 0; position <= block.Length;) {
            int lineEnd = block.IndexOfAny(LineBreaks, position);
            if (lineEnd < 0) lineEnd = block.Length;
            string line = block.Substring(position, lineEnd - position);
            position = lineEnd + (lineEnd + 1 < block.Length && block[lineEnd] == '\r' && block[lineEnd + 1] == '\n' ? 2 : 1);
            if (line.Length > 0 && (line[0] == ' ' || line[0] == '\t') && currentName != null) {
                foldedValue ??= new StringBuilder();
                if (foldedValue.Length == 0) foldedValue.Append(currentValue);
                if (foldedValue.Length > 0) foldedValue.Append(' ');
                foldedValue.Append(line.Trim());
                continue;
            }

            Flush();
            int colon = line.IndexOf(':');
            if (colon <= 0 || string.IsNullOrWhiteSpace(line.Substring(0, colon))) {
                if (line.Length > 0) {
                    diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_HEADER_MALFORMED",
                        "A header line without a valid field name was ignored.", OfficeDiagnosticSeverity.Warning,
                        string.Concat(location, "/header[", malformedIndex.ToString(CultureInfo.InvariantCulture), "]")));
                    malformedIndex++;
                }
                continue;
            }
            string rawName = line.Substring(0, colon);
            if (!IsValidFieldName(rawName)) {
                diagnostics.Add(new EmailDiagnostic(
                    InvalidFieldNameDiagnosticCode,
                    "A MIME header field name contains whitespace, non-ASCII text, or another invalid character.",
                    OfficeDiagnosticSeverity.Warning,
                    string.Concat(location, "/header[", malformedIndex.ToString(CultureInfo.InvariantCulture), "]")));
                malformedIndex++;
            }
            currentName = rawName.Trim();
            currentValue = line.Substring(colon + 1).Trim();
        }
        Flush();

        return headerEnd + separatorLength;
    }

    private static bool IsSingletonContentHeader(string value) {
        foreach (string name in SingletonContentHeaders) {
            if (string.Equals(name, value, StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    private static bool IsValidFieldName(string value) {
        if (value.Length == 0) return false;
        foreach (char character in value) {
            if (character < '!' || character > '~' || character == ':') return false;
        }
        return true;
    }

    internal static string? GetValue(IReadOnlyList<EmailHeader> headers, string name) {
        for (int index = 0; index < headers.Count; index++) {
            EmailHeader header = headers[index];
            if (string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase)) return header.Value;
        }
        return null;
    }

    internal static string? GetValue(IEnumerable<EmailHeader> headers, string name) {
        EmailHeader? header = headers.FirstOrDefault(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase));
        return header?.Value;
    }

    internal static IEnumerable<string> GetValues(IEnumerable<EmailHeader> headers, string name) {
        return headers.Where(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase)).Select(item => item.Value);
    }

    /// <summary>Returns the unfolded source value before encoded-word decoding.</summary>
    internal static string? GetRawValue(IReadOnlyList<EmailHeader> headers, string name) {
        for (int index = 0; index < headers.Count; index++) {
            EmailHeader header = headers[index];
            if (string.Equals(header.Name, name, StringComparison.OrdinalIgnoreCase)) return header.RawValue ?? header.Value;
        }
        return null;
    }

    /// <inheritdoc cref="GetRawValue(IReadOnlyList{EmailHeader}, string)"/>
    internal static string? GetRawValue(IEnumerable<EmailHeader> headers, string name) {
        EmailHeader? header = headers.FirstOrDefault(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase));
        return header?.RawValue ?? header?.Value;
    }

    /// <summary>Returns unfolded source values before encoded-word decoding.</summary>
    internal static IEnumerable<string> GetRawValues(IEnumerable<EmailHeader> headers, string name) {
        return headers.Where(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase))
            .Select(item => item.RawValue ?? item.Value);
    }

    internal static void ReportDuplicateSingletonHeaders(
        IReadOnlyList<EmailHeader> headers,
        IList<EmailDiagnostic> diagnostics,
        string location) {
        foreach (string name in SingletonContentHeaders) {
            int count = 0;
            for (int index = 0; index < headers.Count; index++) {
                if (string.Equals(headers[index].Name, name, StringComparison.OrdinalIgnoreCase)) count++;
            }
            if (count <= 1) continue;
            diagnostics.Add(new EmailDiagnostic(
                DuplicateSingletonHeaderDiagnosticCode,
                string.Concat("MIME entity declares singleton header '", name, "' more than once."),
                OfficeDiagnosticSeverity.Warning,
                location));
        }
    }

    private static int SkipUtf8Bom(byte[] bytes, int offset, int end) =>
        end - offset >= 3 && bytes[offset] == 0xef && bytes[offset + 1] == 0xbb && bytes[offset + 2] == 0xbf
            ? offset + 3 : offset;

    private static int FindHeaderEnd(byte[] data, int offset, int end, out int separatorLength, int scanStart = 0) {
        if (offset < end && data[offset] == '\r') {
            separatorLength = offset + 1 < end && data[offset + 1] == '\n' ? 2 : 1;
            return offset;
        }
        if (offset < end && data[offset] == '\n') {
            separatorLength = 1;
            return offset;
        }
        for (int i = Math.Max(offset, scanStart); i < end; i++) {
#if NET8_0_OR_GREATER
            int newline = data.AsSpan(i, end - i).IndexOfAny((byte)'\r', (byte)'\n');
            if (newline < 0) break;
            i += newline;
#endif
            if (i + 3 < end && data[i] == '\r' && data[i + 1] == '\n' && data[i + 2] == '\r' && data[i + 3] == '\n') {
                separatorLength = 4;
                return i;
            }
            if (i + 1 < end && data[i] == '\n' && data[i + 1] == '\n') {
                separatorLength = 2;
                return i;
            }
            if (i + 1 < end && data[i] == '\r' && data[i + 1] == '\r') {
                separatorLength = 2;
                return i;
            }
        }
        separatorLength = 0;
        return end;
    }
}
