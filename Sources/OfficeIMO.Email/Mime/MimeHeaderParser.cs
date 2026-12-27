
namespace OfficeIMO.Email;

internal static class MimeHeaderParser {
    internal const string DuplicateSingletonHeaderDiagnosticCode = "EMAIL_MIME_SINGLETON_HEADER_DUPLICATE";
    internal const string InvalidUtf8HeaderDiagnosticCode = "EMAIL_MIME_HEADER_UTF8_INVALID";
    internal const string LegacyCharsetHeaderDiagnosticCode = "EMAIL_MIME_HEADER_CHARSET_FALLBACK";
    internal const string EncodedWordInStructuredHeaderDiagnosticCode = "EMAIL_MIME_STRUCTURED_HEADER_ENCODED_WORD";
    internal const string InvalidFieldNameDiagnosticCode = "EMAIL_MIME_HEADER_FIELD_NAME_INVALID";
    // A UTF-8 BOM and the blank line can sit outside the configured header byte count.
    private const int BytesAroundHeaders = 16;
    private static readonly Encoding StrictUtf8 = new UTF8Encoding(false, true);
    private static readonly char[] AsciiWhiteSpace = { ' ', '\t', '\r', '\n', '\f', '\v' };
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
        byte[] captured = CaptureBlock(input.Read, options.MaxHeaderBytes, cancellationToken, out int length);
        var headers = new List<EmailHeader>();
        Parse(captured, 0, length, options, headers, diagnostics, location, hasBody: false);
        if (headers.Count == 0) throw new InvalidDataException("The indexed payload has no RFC message headers.");
        var document = new EmailDocument { Format = EmailFileFormat.Eml, OutlookItemKind = OutlookItemKind.Message };
        MimeParser.PopulateEnvelope(document, headers, diagnostics, location, includeRecipients: false);
        MimeMessageMetadataProjection.Apply(document, headers);
        return document;
    }

    /// <summary>
    /// Reads up to the end of a header block without reading much of the body that follows it. With <paramref name="hasBody"/>
    /// the body can follow without a blank line.
    /// </summary>
    /// <returns>A buffer whose first <paramref name="length"/> bytes are the header block and its blank line.</returns>
    internal static byte[] CaptureBlock(Func<byte[], int, int, int> read, int maxHeaderBytes,
        CancellationToken cancellationToken, out int length, bool hasBody = false) {
        long captureLimit = (long)maxHeaderBytes + BytesAroundHeaders;
        using var captured = new MemoryStream();
        var buffer = new byte[1024];
        int scanStart = 0;
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int allowed = (int)Math.Min(buffer.Length, captureLimit - captured.Length);
            if (allowed == 0) {
                length = checked((int)captured.Length);
                if (hasBody && StartsBodyWithoutBlankLine(captured.GetBuffer(), length, maxHeaderBytes, read, cancellationToken)) break;
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderBytes), maxHeaderBytes + 1L, maxHeaderBytes);
            }
            int count = read(buffer, 0, allowed);
            if (count == 0) break;
            captured.Write(buffer, 0, count);
            length = checked((int)captured.Length);
            byte[] bytes = captured.GetBuffer();
            int offset = SkipUtf8Bom(bytes, 0, length);
            int end = FindHeaderEnd(bytes, offset, length, out int separatorLength, scanStart);
            // A line ending at the end of what was read so far may still continue.
            if (separatorLength != 0 && end + separatorLength < length) {
                length = end + separatorLength;
                return bytes;
            }
            scanStart = length;
            while (scanStart > offset && (bytes[scanStart - 1] == '\r' || bytes[scanStart - 1] == '\n')) scanStart--;
        }
        length = checked((int)captured.Length);
        return captured.GetBuffer();
    }

    // Mailers in Japanese, Chinese, Korean and Cyrillic locales put raw Shift-JIS, GBK or KOI8-R bytes in headers.
    // Such a field is decoded with the first charset the message declares for its text (its own Content-Type, or the
    // first text part of a multipart message), provided the charset keeps ASCII intact.
    private static Encoding? ResolveDeclaredCharset(string? declared, out string charset) {
        charset = declared == null ? string.Empty : MimeTextCodec.NormalizeCharset(declared);
        if (declared == null || charset is "utf-8" or "us-ascii" or "ascii") return null;
        try {
            Encoding encoding = MimeTextCodec.ResolveStrictEncoding(charset);
            return encoding.GetString(AsciiProbe) == "Az:\r\n" ? encoding : null;
        } catch (Exception exception) when (exception is DecoderFallbackException
                                            || exception is ArgumentException
                                            || exception is NotSupportedException) {
            return null;
        }
    }

    /// <summary>The charset that the text of a message or part declares, looked for in a limited part of its start.</summary>
    internal static string? FindTextCharset(byte[] data, int offset, int headerBytes, int end) =>
        FindTextCharset(Latin1(data, offset, Math.Min(end - offset, headerBytes + DeclaredCharsetSearchBytes)));

    /// <summary>
    /// Decodes the fields of a header block that is not UTF-8 one by one, so a single field in an old charset does not
    /// damage the others. The block is held as one character for each byte.
    /// </summary>
    private sealed class RawFieldDecoder {
        private readonly Func<string?> _findCharset;
        private Encoding? _declared;
        private string _declaredName = string.Empty;
        private bool _charsetRead;

        internal RawFieldDecoder(Func<string?> findCharset) {
            _findCharset = findCharset;
        }

        internal string? DeclaredCharsetUsed { get; private set; }
        internal bool Guessed { get; private set; }

        internal string Decode(string field) {
            int index = 0;
            while (index < field.Length && field[index] < 0x80) index++;
            if (index == field.Length) return field;
            var bytes = new byte[field.Length];
            for (index = 0; index < bytes.Length; index++) bytes[index] = (byte)field[index];
            try {
                return StrictUtf8.GetString(bytes);
            } catch (DecoderFallbackException) {
            }
            // UTF-8 that was cut inside a character, as some mailers do with long subjects, stays UTF-8.
            string lenient = Encoding.UTF8.GetString(bytes);
            int replaced = 0, decoded = 0;
            foreach (char character in lenient) {
                if (character == '\uFFFD') replaced++;
                else if (character >= 0x80) decoded++;
            }
            if (decoded > replaced * 2) {
                Guessed = true;
                return lenient;
            }
            if (!_charsetRead) {
                _charsetRead = true;
                _declared = ResolveDeclaredCharset(_findCharset(), out _declaredName);
            }
            if (_declared != null) {
                try {
                    string value = _declared.GetString(bytes);
                    DeclaredCharsetUsed = _declaredName;
                    return value;
                } catch (DecoderFallbackException) {
                }
            }
            Guessed = true;
            return MimeTextCodec.DecodeWindows1252(bytes);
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
            int contentEnd = lineEnd < 0 ? end : lineEnd;
            while (contentEnd > position && text[contentEnd - 1] == '\r') contentEnd--;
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
            int contentEnd = lineEnd;
            while (contentEnd > position && text[contentEnd - 1] == '\r') contentEnd--;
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
        IList<EmailHeader> headers, IList<EmailDiagnostic> diagnostics, string location, Func<string?>? messageCharset = null,
        bool hasBody = true) {
        int end = offset + count;
        offset = SkipUtf8Bom(data, offset, end);
        int headerEnd = FindHeaderEnd(data, offset, end, out int separatorLength);
        // A blank line further on than the headers may reach belongs to the body.
        if (hasBody && (separatorLength == 0 || headerEnd - offset > options.MaxHeaderBytes)) {
            int bodyStart = FindBodyWithoutBlankLine(data, offset, end, options.MaxHeaderBytes);
            if (separatorLength == 0 || bodyStart - offset <= options.MaxHeaderBytes) {
                headerEnd = bodyStart;
                separatorLength = 0;
            }
        }
        if (separatorLength == 0 && headerEnd < end) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MIME_HEADER_NOT_CLOSED",
                "No blank line ends the headers; the text from the first line that is not a header field was read as the body.",
                OfficeDiagnosticSeverity.Warning, location));
        }
        int headerBytes = headerEnd - offset;
        if (headerBytes > options.MaxHeaderBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderBytes), headerBytes, options.MaxHeaderBytes);
        }

        string block;
        RawFieldDecoder? rawFields = null;
        try {
            block = StrictUtf8.GetString(data, offset, headerBytes);
        } catch (DecoderFallbackException) {
            block = Latin1(data, offset, headerBytes);
            int blockStart = offset;
            rawFields = new RawFieldDecoder(() =>
                FindTextCharset(data, blockStart, headerBytes, end) ?? messageCharset?.Invoke());
        }
        string? currentName = null;
        string currentValue = string.Empty;
        // Only a folded value is put together from several lines.
        StringBuilder? foldedValue = null;
        int malformedIndex = 0;

        // White space outside ASCII is only recognized once the bytes of a raw field were decoded.
        string Trim(string value) => rawFields == null ? value.Trim() : value.Trim(AsciiWhiteSpace);

        void Flush() {
            if (currentName == null) return;
            if (headers.Count >= options.MaxHeaderCount) {
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderCount), headers.Count + 1, options.MaxHeaderCount);
            }
            string rawValue = foldedValue is { Length: > 0 } ? Trim(foldedValue.ToString()) : currentValue;
            if (rawFields != null) {
                currentName = rawFields.Decode(currentName).Trim();
                rawValue = rawFields.Decode(rawValue).Trim();
            }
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
            position = lineEnd + Math.Max(1, GetLineEndingLength(block, lineEnd));
            if (line.Length > 0 && (line[0] == ' ' || line[0] == '\t') && currentName != null) {
                foldedValue ??= new StringBuilder();
                if (foldedValue.Length == 0) foldedValue.Append(currentValue);
                if (foldedValue.Length > 0) foldedValue.Append(' ');
                foldedValue.Append(Trim(line));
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
            currentName = Trim(rawName);
            currentValue = Trim(line.Substring(colon + 1));
        }
        Flush();
        if (rawFields?.DeclaredCharsetUsed != null) {
            diagnostics.Add(new EmailDiagnostic(
                LegacyCharsetHeaderDiagnosticCode,
                string.Concat("A MIME header block contains raw 8-bit text that is not UTF-8; it was decoded with the message charset ",
                    rawFields.DeclaredCharsetUsed, "."),
                OfficeDiagnosticSeverity.Warning,
                location));
        }
        if (rawFields?.Guessed == true) {
            diagnostics.Add(new EmailDiagnostic(
                InvalidUtf8HeaderDiagnosticCode,
                "A MIME header block contains an invalid UTF-8 byte sequence. Fields that are mostly UTF-8 keep a replacement character; Windows-1252 recovery was used for the others.",
                OfficeDiagnosticSeverity.Warning,
                location));
        }

        return headerEnd + separatorLength;
    }

    private static bool IsSingletonContentHeader(string value) {
        foreach (string name in SingletonContentHeaders) {
            if (string.Equals(name, value, StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    internal static bool IsValidFieldName(string value) {
        if (value.Length == 0) return false;
        foreach (char character in value) {
            if (!IsValidFieldNameCharacter(character)) return false;
        }
        return true;
    }

    internal static bool IsValidFieldNameCharacter(char character) => character >= '!' && character <= '~' && character != ':';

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

    /// <summary>
    /// Where the body starts in an entity without a blank line: at the first line that neither is a field nor continues
    /// one. Such a line above the first field, as mailbox files have, is not the body.
    /// </summary>
    private static int FindBodyWithoutBlankLine(byte[] data, int offset, int end, int maxHeaderBytes) {
        bool hasField = false;
        int firstText = end;
        // Both ways of reading a message look at the same lines. Headers may fill the limit, so the body can start right at it.
        long limit = (long)offset + maxHeaderBytes;
        for (int start = offset; start < end && start <= limit;) {
            int lineEnd = start;
            while (lineEnd < end && data[lineEnd] != '\r' && data[lineEnd] != '\n') lineEnd++;
            int text = start;
            while (text < lineEnd && data[text] <= ' ') text++;
            if (text < lineEnd && data[start] != ' ' && data[start] != '\t') {
                if (IsField(data, start, lineEnd)) hasField = true;
                else if (hasField) return start;
                else if (firstText == end) firstText = start;
            }
            start = lineEnd + Math.Max(1, GetLineEndingLength(data, lineEnd, end));
        }
        return hasField ? end : firstText;
    }

    /// <summary>Whether headers without a blank line end inside the part of the entity that was captured.</summary>
    private static bool StartsBodyWithoutBlankLine(byte[] data, int length, int maxHeaderBytes, Func<byte[], int, int, int> read,
        CancellationToken cancellationToken) {
        int start = FindBodyWithoutBlankLine(data, SkipUtf8Bom(data, 0, length), length, maxHeaderBytes);
        if (start == length) return false;
        for (int index = start; index < length; index++) {
            if (data[index] == '\r' || data[index] == '\n') return true;
        }
        // The capture ends inside this line, so the rest shows whether it is a field after all.
        int position = start;
        while (position < length && IsNameByte(data[position])) position++;
        bool inName = position == length;
        while (position < length && (data[position] == ' ' || data[position] == '\t')) position++;
        if (position < length) return true;
        var buffer = new byte[1024];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = read(buffer, 0, buffer.Length);
            if (count == 0) return true;
            for (int index = 0; index < count; index++) {
                if (inName && IsNameByte(buffer[index])) continue;
                inName = false;
                if (buffer[index] != ' ' && buffer[index] != '\t') return buffer[index] != ':';
            }
        }
    }

    private static bool IsNameByte(byte value) => value is > (byte)' ' and < 0x7F and not (byte)':';

    private static bool IsField(byte[] data, int start, int end) {
        int position = start;
        while (position < end && IsNameByte(data[position])) position++;
        if (position == start) return false;
        while (position < end && (data[position] == ' ' || data[position] == '\t')) position++;
        return position < end && data[position] == ':';
    }

    private static int SkipUtf8Bom(byte[] bytes, int offset, int end) =>
        end - offset >= 3 && bytes[offset] == 0xef && bytes[offset + 1] == 0xbb && bytes[offset + 2] == 0xbf
            ? offset + 3 : offset;

    /// <summary>
    /// Finds the first blank line. Gateways mix line endings, so any two line endings in a row are one, except a lone
    /// carriage return after a line feed, which is a damaged character rather than an empty line.
    /// </summary>
    private static int FindHeaderEnd(byte[] data, int offset, int end, out int separatorLength, int scanStart = 0) {
        separatorLength = GetLineEndingLength(data, offset, end);
        if (separatorLength != 0) return offset;
        for (int i = Math.Max(offset, scanStart); i < end; i++) {
            int newline = data.AsSpan(i, end - i).IndexOfAny((byte)'\r', (byte)'\n');
            if (newline < 0) break;
            i += newline;
            int first = GetLineEndingLength(data, i, end);
            int next = i + first;
            int second = GetLineEndingLength(data, next, end);
            if (second != 0 && (data[next + second - 1] == '\n' || data[next - 1] == '\r')) {
                separatorLength = first + second;
                return i;
            }
            i = next - 1;
        }
        separatorLength = 0;
        return end;
    }

    /// <summary>
    /// Length of the line ending at a position, or zero. Files that were saved in text mode twice end each line with
    /// CR CR LF, which counts as one ending.
    /// </summary>
    internal static int GetLineEndingLength(byte[] data, int position, int end) {
        if (position >= end) return 0;
        if (data[position] == '\n') return 1;
        if (data[position] != '\r') return 0;
        if (position + 1 < end && data[position + 1] == '\n') return 2;
        return position + 2 < end && data[position + 1] == '\r' && data[position + 2] == '\n' ? 3 : 1;
    }

    private static int GetLineEndingLength(string text, int position) {
        if (position >= text.Length) return 0;
        if (text[position] == '\n') return 1;
        if (text[position] != '\r') return 0;
        if (position + 1 < text.Length && text[position + 1] == '\n') return 2;
        return position + 2 < text.Length && text[position + 1] == '\r' && text[position + 2] == '\n' ? 3 : 1;
    }

    /// <summary>True when the first line of a message ends with CR CR LF.</summary>
    internal static bool HasDoubledCarriageReturns(byte[] data, int offset, int end) {
        while (offset < end && data[offset] != '\r' && data[offset] != '\n') offset++;
        return GetLineEndingLength(data, offset, end) == 3;
    }
}
