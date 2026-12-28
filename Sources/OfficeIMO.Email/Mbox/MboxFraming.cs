namespace OfficeIMO.Email;

/// <summary>Decides where an mbox message ends when its headers declare a Content-Length.</summary>
internal static class MboxFraming {
    /// <summary>Bytes needed after a declared body to recognize two line endings and the next separator.</summary>
    internal const int TailLength = 9;
    private const string Separator = "From ";
    private const string FieldName = "Content-Length";
    private static readonly char[] Blanks = { ' ', '\t' };

    internal static bool RequiresLength(MboxVariant variant) => variant is MboxVariant.Mboxcl or MboxVariant.Mboxcl2;

    /// <summary>The mboxo and mboxrd formats end a message at the next separator whatever its headers say.</summary>
    internal static bool UsesLength(MboxVariant variant) => variant == MboxVariant.Auto || RequiresLength(variant);

    /// <summary>Returns the declared body length, or -1 when it is absent, malformed or contradictory.</summary>
    internal static long ReadLength(byte[] data, int start, int end) {
        long length = -1;
        while (start < end) {
            int lineEnd = start;
            while (lineEnd < end && data[lineEnd] != '\r' && data[lineEnd] != '\n') lineEnd++;
            if (TryFindFieldValue(data, start, lineEnd, out int valueStart)) {
                if (!TryParseLength(data, valueStart, lineEnd, out long value) || (length >= 0 && length != value)) return -1;
                length = value;
            }
            start = lineEnd;
            if (start < end && data[start] == '\r') start++;
            if (start < end && data[start] == '\n') start++;
        }
        return length;
    }

    internal static bool TryFindFieldValue(byte[] data, int start, int end, out int valueStart) {
        valueStart = 0;
        if (end - start <= FieldName.Length) return false;
        for (int index = 0; index < FieldName.Length; index++) {
            if (char.ToLowerInvariant((char)data[start + index]) != char.ToLowerInvariant(FieldName[index])) return false;
        }
        int position = start + FieldName.Length;
        while (position < end && IsBlank(data[position])) position++;
        if (position == end || data[position] != ':') return false;
        valueStart = position + 1;
        return true;
    }

    private static bool TryParseLength(byte[] data, int start, int end, out long length) {
        length = 0;
        while (start < end && IsBlank(data[start])) start++;
        while (end > start && IsBlank(data[end - 1])) end--;
        if (start == end) return false;
        for (; start < end; start++) {
            int digit = data[start] - '0';
            if (digit < 0 || digit > 9 || length > (long.MaxValue - 9) / 10) return false;
            length = length * 10 + digit;
        }
        return true;
    }

    /// <summary>
    /// Whether the bytes after a declared body are the end of the input or the next separator, after at most two line endings.
    /// Any other content means the declared length is wrong.
    /// </summary>
    internal static bool EndsMessage(byte[] data, int start, int count, bool precededByLineEnding) {
        int end = start + count;
        int position = start;
        for (int endings = 0; endings < 2 && position < end; endings++) {
            if (data[position] == '\r') {
                position++;
                if (position < end && data[position] == '\n') position++;
            } else if (data[position] == '\n') position++;
            else break;
        }
        if (position == end) return true;
        return (position > start || precededByLineEnding) && IsFromLine(data, position, end);
    }

    /// <summary>
    /// Returns the end of a message without the blank line that separates it from the next one. A message whose end was
    /// found from a separator includes that line.
    /// </summary>
    internal static int TrimSeparatingLine(byte[] data, int start, int end) {
        int lineEnd = end;
        if (lineEnd > start && data[lineEnd - 1] == '\n') lineEnd--;
        if (lineEnd > start && data[lineEnd - 1] == '\r') lineEnd--;
        bool isBlankLine = lineEnd < end && (lineEnd == start || data[lineEnd - 1] is (byte)'\n' or (byte)'\r');
        return isBlankLine ? lineEnd : end;
    }

    /// <summary>
    /// Whether a stream that starts with a separator holds a second message. Many mailboxes have no blank line before a
    /// separator, and some have separators without a date, so the line itself or the header field after it must show what
    /// it is. A sentence that starts with "From " does not turn one message into a mailbox.
    /// </summary>
    internal static bool HasSecondMessage(Stream input, CancellationToken cancellationToken) {
        // Longer than any separator, whose sender can take more than 254 characters before the date.
        const int inspectedLineLength = 1024;
        var buffer = new byte[81920];
        var line = new byte[inspectedLineLength];
        int length = 0;
        bool firstLine = true;
        bool maySeparate = false;
        // Carriage returns since the last line ended. The second one starts CR CR LF or is a blank line of its own.
        int carriageReturns = 0;
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = input.Read(buffer, 0, buffer.Length);
            if (read == 0) return EndLine();
            for (int index = 0; index < read; index++) {
                byte value = buffer[index];
                if (value == '\n' && carriageReturns > 0) {
                    carriageReturns = 0;
                    continue;
                }
                if (carriageReturns == 2) {
                    EndLine();
                    carriageReturns = 1;
                }
                if (value == '\r') {
                    if (carriageReturns++ == 0 && EndLine()) return true;
                    continue;
                }
                carriageReturns = 0;
                if (value == '\n') {
                    if (EndLine()) return true;
                } else if (length < line.Length) {
                    line[length++] = value;
                }
            }
        }

        bool EndLine() {
            bool isSecondMessage = maySeparate && IsHeaderField(line, 0, length);
            maySeparate = false;
            if (!firstLine && !isSecondMessage && IsFromLine(line, 0, length)) {
                bool dated = IsDatedSeparator(line, 0, length);
                EmailMailboxReader.ParseEnvelope(Encoding.ASCII.GetString(line, 0, length), out string? sender, out _);
                isSecondMessage = HasEnvelopeDate(line, 0, length);
                maySeparate = dated || IsEnvelopeSender(sender);
            }
            firstLine = false;
            length = 0;
            return isSecondMessage;
        }
    }

    // "From anna@example.com:" introduces a quotation.
    private static bool IsEnvelopeSender(string? sender) => sender is "MAILER-DAEMON" or "-" ||
        sender?.IndexOf('@') > 0 && char.IsLetterOrDigit(sender[sender.Length - 1]);

    internal static bool IsHeaderField(byte[] line, int start, int length) {
        int position = start;
        while (position < length && line[position] > 32 && line[position] < 127 && line[position] != ':') position++;
        // A time such as "2:30" is no field.
        bool isName = position > start && char.IsLetterOrDigit((char)line[start]);
        for (int index = start; isName && !char.IsLetter((char)line[index]); index++) isName = index + 1 < position;
        if (!isName) return false;
        while (position < length && IsBlank(line[position])) position++;
        // The colon of a web address is followed by a slash.
        return position < length && line[position] == ':' && !(position + 1 < length && line[position + 1] == '/');
    }

    /// <summary>Whether a line that starts with "From " begins the next message.</summary>
    /// <param name="data">Buffer that holds the line.</param>
    /// <param name="start">First byte of the line.</param>
    /// <param name="end">End of the line without its line ending.</param>
    /// <param name="variant">Convention requested by the caller.</param>
    /// <param name="insideDeclaredBody">Whether a usable Content-Length covers the line.</param>
    /// <param name="afterDeclaredBody">Whether a usable Content-Length ended before the line.</param>
    /// <param name="precedesHeader">Tells whether the next line is a header field. It is asked only when nothing else decides.</param>
    internal static bool StartsNextMessage(byte[] data, int start, int end, MboxVariant variant,
        bool insideDeclaredBody, bool afterDeclaredBody, Func<bool> precedesHeader) {
        if (afterDeclaredBody) return true;
        // Without a stated variant, a stale length that happens to reach a later separator must not hide the messages before it.
        if (insideDeclaredBody) return variant == MboxVariant.Auto && IsDatedSeparator(data, start, end);
        // An mboxcl2 body holds unescaped "From " lines, so recovery accepts only lines that look like real separators.
        bool dated = IsDatedSeparator(data, start, end);
        if (variant == MboxVariant.Mboxcl2) return dated;
        // Some programs do not escape a sentence that starts with "From ".
        return HasEnvelopeDate(data, start, end) || !IsSentence(data, start, end) && precedesHeader();
    }

    /// <summary>
    /// Whether a "From " line has several words without an address or any part of a date. It is read as text, because the line
    /// after it can look like a header field by chance.
    /// </summary>
    internal static bool IsSentence(byte[] data, int start, int end) {
        ReadDateParts(data, start, end, out bool time, out bool year);
        if (time || year || HasEnvelopeDate(data, start, end)) return false;
        string line = Encoding.ASCII.GetString(data, start, end - start);
        EmailMailboxReader.ParseEnvelope(line, out string? sender, out _);
        return (sender == "-" || !IsEnvelopeSender(sender)) && line.Substring(Separator.Length).Trim().IndexOfAny(Blanks) >= 0;
    }

    /// <summary>Selects the escaping convention of one message.</summary>
    internal static MboxVariant ResolveVariant(MboxVariant requested, byte[] message, bool hasUnescapedSeparator,
        CancellationToken cancellationToken) =>
        requested != MboxVariant.Auto ? requested
        : hasUnescapedSeparator ? MboxVariant.Mboxcl2
        : EmailMailboxReader.DetectVariant(message, cancellationToken);

    internal static EmailDiagnostic CreateLengthDiagnostic(string? location = null) => new EmailDiagnostic(
        "EMAIL_MBOX_CONTENT_LENGTH_INVALID",
        "The message has no Content-Length that ends at a message boundary. Its end was found from the next From separator.",
        OfficeDiagnosticSeverity.Warning, location);

    internal static bool IsFromLine(byte[] data, int start, int end) {
        if (end - start < Separator.Length) return false;
        for (int index = 0; index < Separator.Length; index++) if (data[start + index] != Separator[index]) return false;
        return true;
    }

    /// <summary>Whether the line has a complete date, in the usual form or as in "2026-03-02T10:00:00Z".</summary>
    private static bool HasEnvelopeDate(byte[] data, int start, int end) {
        if (!IsDatedSeparator(data, start, end) && !HasIsoDate(data, start, end)) return false;
        EmailMailboxReader.ParseEnvelope(Encoding.ASCII.GetString(data, start, end - start), out _, out DateTimeOffset? date);
        return date.HasValue;
    }

    // Separators carry a time and a year; prose that starts with "From " rarely has both.
    private static bool IsDatedSeparator(byte[] data, int start, int end) {
        ReadDateParts(data, start, end, out bool time, out bool year);
        return time && year;
    }

    private static void ReadDateParts(byte[] data, int start, int end, out bool time, out bool year) {
        time = false;
        year = false;
        int position = start + Separator.Length;
        while (position < end && !(time && year)) {
            while (position < end && IsBlank(data[position])) position++;
            int tokenStart = position;
            while (position < end && !IsBlank(data[position])) position++;
            time |= IsTime(data, tokenStart, position);
            year |= position - tokenStart == 4 && AreDigits(data, tokenStart, position);
        }
    }

    private static bool HasIsoDate(byte[] data, int start, int end) {
        for (int index = start + Separator.Length; index + 16 <= end; index++) {
            if (IsBlank(data[index - 1]) && AreDigits(data, index, index + 4) && data[index + 4] == '-' && AreDigits(data, index + 5, index + 7) &&
                data[index + 7] == '-' && AreDigits(data, index + 8, index + 10) && data[index + 10] == 'T' &&
                IsTime(data, index + 11, index + 16)) return true;
        }
        return false;
    }

    private static bool IsTime(byte[] data, int start, int end) {
        int hourEnd = start;
        while (hourEnd < end && data[hourEnd] != ':') hourEnd++;
        if (hourEnd - start is not (1 or 2) || !AreDigits(data, start, hourEnd)) return false;
        int rest = end - hourEnd;
        return rest is 3 or 6 && AreDigits(data, hourEnd + 1, hourEnd + 3) &&
            (rest == 3 || (data[hourEnd + 3] == ':' && AreDigits(data, hourEnd + 4, end)));
    }

    private static bool AreDigits(byte[] data, int start, int end) {
        for (int index = start; index < end; index++) if (data[index] < '0' || data[index] > '9') return false;
        return end > start;
    }

    private static bool IsBlank(byte value) => value == ' ' || value == '\t';

    internal static bool StartsWith(byte[] data, int offset, string value) {
        if (offset < 0 || offset + value.Length > data.Length) return false;
        for (int index = 0; index < value.Length; index++) if (data[offset + index] != value[index]) return false;
        return true;
    }

    internal static bool HasUtf8Bom(byte[] data) => data.Length >= 3 &&
        data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF;
}
