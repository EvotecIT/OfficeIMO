namespace OfficeIMO.Email;

/// <summary>Reads mboxo, mboxrd, mboxcl and mboxcl2 mailboxes one message at a time. Use <see cref="EmailMailbox.Load(string, EmailMailboxLoadOptions?, CancellationToken)"/> to load a whole mailbox.</summary>
internal sealed class EmailMailboxReader {
    private readonly EmailMailboxLoadOptions _options;

    /// <summary>Creates a reader with the default limits.</summary>
    public EmailMailboxReader() : this(new EmailMailboxLoadOptions()) { }

    /// <summary>Creates a reader with the given limits. Later changes to the options do not affect the reader.</summary>
    public EmailMailboxReader(EmailMailboxLoadOptions options) {
        _options = (options ?? throw new ArgumentNullException(nameof(options))).Clone().Validated();
    }

    /// <summary>Limits used by this reader.</summary>
    public EmailMailboxLoadOptions Options => _options.Clone();

    /// <summary>Reads a mailbox file.</summary>
    internal EmailMailboxReadResult Read(string filePath, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (FileStream stream = File.OpenRead(filePath)) return Read(stream, cancellationToken);
    }

    /// <summary>Reads mailbox bytes.</summary>
    internal EmailMailboxReadResult Read(byte[] data, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(data);
        cancellationToken.ThrowIfCancellationRequested();
        if (data.LongLength > _options.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxInputBytes), data.LongLength,
                _options.MaxInputBytes);
        }
        return Parse(data, cancellationToken);
    }

    /// <summary>
    /// Reads without closing the stream. Seekable streams are read from the beginning and restored to their
    /// original position; non-seekable streams are read forward from their current position.
    /// </summary>
    internal EmailMailboxReadResult Read(Stream stream, CancellationToken cancellationToken = default) {
        byte[] data;
        try {
            data = EmailByteReader.ReadAll(stream, _options.MaxInputBytes, cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email && exception.LimitName == nameof(EmailLoadOptions.MaxInputBytes)) {
            throw CreateMailboxLimitException(exception);
        }
        return Parse(data, cancellationToken);
    }

    /// <summary>Asynchronously reads a mailbox file.</summary>
    internal async Task<EmailMailboxReadResult> ReadAsync(string filePath, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        using (FileStream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read,
            81920, FileOptions.Asynchronous | FileOptions.SequentialScan)) {
            return await ReadAsync(stream, cancellationToken).ConfigureAwait(false);
        }
    }

    /// <summary>
    /// Asynchronously reads without closing the stream. Seekable streams are read from the beginning and restored
    /// to their original position; non-seekable streams are read forward.
    /// </summary>
    internal async Task<EmailMailboxReadResult> ReadAsync(Stream stream, CancellationToken cancellationToken = default) {
        byte[] data;
        try {
            data = await EmailByteReader.ReadAllAsync(stream, _options.MaxInputBytes, cancellationToken)
                .ConfigureAwait(false);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email && exception.LimitName == nameof(EmailLoadOptions.MaxInputBytes)) {
            throw CreateMailboxLimitException(exception);
        }
        return Parse(data, cancellationToken);
    }

    /// <summary>Enumerates a mailbox file while retaining at most one decoded message in memory.</summary>
    public IEnumerable<EmailMailboxEntryReadResult> ReadEntries(string path,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(path);
        return EnumerateFile(path, cancellationToken);
    }

    /// <summary>
    /// Enumerates a caller-owned mailbox stream while retaining at most one decoded message in memory.
    /// Seekable streams are restored to their original position when enumeration ends or is disposed.
    /// </summary>
    public IEnumerable<EmailMailboxEntryReadResult> ReadEntries(Stream stream,
        CancellationToken cancellationToken = default) => MboxStreamReader.Read(stream, _options, cancellationToken);

    private IEnumerable<EmailMailboxEntryReadResult> EnumerateFile(string filePath,
        CancellationToken cancellationToken) {
        using (FileStream stream = File.OpenRead(filePath)) {
            foreach (EmailMailboxEntryReadResult entry in ReadEntries(stream, cancellationToken)) yield return entry;
        }
    }

    private static OfficeLimitExceededException CreateMailboxLimitException(OfficeLimitExceededException exception) =>
        EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxInputBytes),
            exception.Actual, exception.Limit);

    private EmailMailboxReadResult Parse(byte[] data, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailDiagnostic>();
        var mailbox = new EmailMailbox();
        if (data.Length == 0) return new EmailMailboxReadResult(mailbox, diagnostics.AsReadOnly(), 0);
        List<Envelope> envelopes = FindEnvelopes(data, _options, cancellationToken);
        if (envelopes.Count == 0 || envelopes[0].LineStart != 0) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MBOX_ENVELOPE_MISSING",
                "The mailbox does not begin with an mbox From separator.", OfficeDiagnosticSeverity.Error));
            return new EmailMailboxReadResult(mailbox, diagnostics.AsReadOnly(), data.LongLength);
        }
        var reader = new EmailDocumentReader(_options.LoadOptions);
        for (int index = 0; index < envelopes.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            Envelope envelope = envelopes[index];
            int end = envelope.BodyEnd >= 0 ? envelope.BodyEnd
                : MboxFraming.TrimSeparatingLine(data, envelope.MessageStart,
                    index + 1 < envelopes.Count ? envelopes[index + 1].LineStart : data.Length);
            byte[] messageBytes = EmailBinary.Slice(data, envelope.MessageStart, end - envelope.MessageStart);
            MboxVariant variant = MboxFraming.ResolveVariant(_options.MboxVariant, messageBytes,
                envelope.BodyEnd >= 0 && envelope.HasUnescapedSeparator, cancellationToken);
            messageBytes = UnescapeOwnedMessage(messageBytes, variant, cancellationToken);
            EmailReadResult message = ReadEntryMessage(reader, messageBytes, _options.LoadOptions, cancellationToken);
            var entry = new EmailMailboxEntry(message.Document) {
                EnvelopeSender = envelope.Sender,
                EnvelopeDate = envelope.Date,
                RawFromLine = envelope.RawLine
            };
            mailbox.AddMessage(entry);
            if (envelope.BodyEnd < 0 && MboxFraming.RequiresLength(_options.MboxVariant)) {
                diagnostics.Add(MboxFraming.CreateLengthDiagnostic(
                    string.Concat("message[", index.ToString(CultureInfo.InvariantCulture), "]")));
            }
            foreach (EmailDiagnostic diagnostic in message.Diagnostics) {
                diagnostics.Add(diagnostic.At(string.Concat("message[", index.ToString(CultureInfo.InvariantCulture), "]",
                    diagnostic.Location == null ? string.Empty : string.Concat("/", diagnostic.Location))));
            }
        }
        return new EmailMailboxReadResult(mailbox, diagnostics.AsReadOnly(), data.LongLength);
    }

    private static List<Envelope> FindEnvelopes(byte[] data, EmailMailboxLoadOptions options,
        CancellationToken cancellationToken) {
        int maximumMessages = options.MaxItems;
        var result = new List<Envelope>();
        Envelope? current = null;
        bool inHeaders = false;
        int lineStart = HasUtf8Bom(data) ? 3 : 0;
        bool firstLine = true;
        while (lineStart < data.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int lineEnd = lineStart;
            while (lineEnd < data.Length && data[lineEnd] != '\r' && data[lineEnd] != '\n') lineEnd++;
            int nextLine = SkipLineEnding(data, lineEnd);
            bool insideBody = current != null && lineStart < current.BodyEnd;
            bool fromLine = MboxFraming.IsFromLine(data, lineStart, lineEnd);
            if (fromLine && (current == null || MboxFraming.StartsNextMessage(data, lineStart, lineEnd, options.MboxVariant,
                    insideBody, current.BodyEnd >= 0 && !insideBody))) {
                if (insideBody) current!.BodyEnd = -1;
                string raw = Encoding.ASCII.GetString(data, lineStart, lineEnd - lineStart);
                ParseEnvelope(raw, out string? sender, out DateTimeOffset? date);
                current = new Envelope(firstLine && lineStart == 3 ? 0 : lineStart, nextLine, raw, sender, date);
                result.Add(current);
                inHeaders = MboxFraming.UsesLength(options.MboxVariant);
                if (result.Count > maximumMessages) {
                    throw EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxItems),
                        result.Count, maximumMessages);
                }
            } else if (fromLine) {
                current!.HasUnescapedSeparator |= insideBody;
            } else if (inHeaders && lineEnd == lineStart) {
                inHeaders = false;
                long length = MboxFraming.ReadLength(data, current!.MessageStart, lineStart);
                if (length >= 0 && length <= data.Length - nextLine) {
                    int bodyEnd = nextLine + (int)length;
                    if (MboxFraming.EndsMessage(data, bodyEnd, data.Length - bodyEnd,
                            length == 0 || data[bodyEnd - 1] == '\n' || data[bodyEnd - 1] == '\r')) current.BodyEnd = bodyEnd;
                }
            }
            lineStart = nextLine;
            firstLine = false;
        }
        return result;
    }

    internal static void ParseEnvelope(string raw, out string? sender, out DateTimeOffset? date) =>
        ParseEnvelope(raw, out sender, out date, out _);

    /// <summary>Whether a line is a separator with a complete date right after the sender, and not a sentence that has one.</summary>
    private static bool IsDatedEnvelope(string raw) {
        ParseEnvelope(raw, out _, out DateTimeOffset? date, out string dateText);
        return date.HasValue && MimeDateParser.StartsWithDate(MimeDateParser.RemoveComments(dateText, out _).Trim());
    }

    private static void ParseEnvelope(string raw, out string? sender, out DateTimeOffset? date, out string dateText) {
        string remainder = raw.Substring(5).Trim();
        // Mail that came over UUCP names the host after the date.
        int host = remainder.IndexOf(" remote from ", StringComparison.Ordinal);
        if (host >= 0) remainder = remainder.Substring(0, host).TrimEnd();
        // Without a sender, two spaces are left before the date.
        if (raw.Length > 5 && raw[5] == ' ' && MimeDateParser.StartsWithDate(remainder) &&
            MimeDateParser.TryParseComplete(remainder, out DateTimeOffset only)) {
            sender = null;
            date = only;
            dateText = remainder;
            return;
        }
        int separator = remainder.IndexOf(' ');
        sender = separator < 0 ? remainder : remainder.Substring(0, separator);
        dateText = separator < 0 ? string.Empty : remainder.Substring(separator + 1).Trim();
        date = MimeDateParser.TryParseComplete(dateText, out DateTimeOffset parsed) ? parsed : null;
    }

    internal static MboxVariant DetectVariant(byte[] message, CancellationToken cancellationToken) {
        int lineStart = 0;
        while (lineStart < message.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int lineEnd = lineStart;
            while (lineEnd < message.Length && message[lineEnd] != '\r' && message[lineEnd] != '\n') lineEnd++;
            int position = lineStart;
            int angles = 0;
            while (position < lineEnd && message[position] == '>') { angles++; position++; }
            if (angles > 1 && StartsWith(message, position, "From ")) return MboxVariant.Mboxrd;
            lineStart = SkipLineEnding(message, lineEnd);
        }
        return MboxVariant.Mboxo;
    }

    // The message is a private snapshot. Compact escaped lines in place so unchanged messages need no output buffer.
    internal static byte[] UnescapeOwnedMessage(byte[] message, MboxVariant variant, CancellationToken cancellationToken) {
        if (variant == MboxVariant.Mboxcl2) return message;
        int lineStart = 0;
        int written = 0;
        while (lineStart < message.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int lineEnd = lineStart;
            while (lineEnd < message.Length && message[lineEnd] != '\r' && message[lineEnd] != '\n') lineEnd++;
            int contentStart = lineStart;
            if (message[lineStart] == '>') {
                int position = lineStart + 1;
                if (variant == MboxVariant.Mboxrd) while (position < lineEnd && message[position] == '>') position++;
                if (StartsWith(message, position, "From ")) contentStart++;
            }

            int nextLine = SkipLineEnding(message, lineEnd);
            int count = nextLine - contentStart;
            if (contentStart != written) Buffer.BlockCopy(message, contentStart, message, written, count);
            written += count;
            lineStart = nextLine;
        }
        if (written != message.Length) Array.Resize(ref message, written);
        return message;
    }

    private static bool StartsWith(byte[] data, int offset, string value) {
        if (offset < 0 || offset + value.Length > data.Length) return false;
        for (int index = 0; index < value.Length; index++) if (data[offset + index] != value[index]) return false;
        return true;
    }

    internal static EmailReadResult ReadEntryMessage(EmailDocumentReader reader, Stream messageStream,
        EmailLoadOptions options, CancellationToken cancellationToken) {
        EmailReadResult result = reader.ReadDocument(messageStream, OfficeIMO.Email.EmailReadContentStorage.TemporaryFiles, "indexed.eml", cancellationToken);
        if (!RequiresHeaderlessFallback(result) && result.Document.Format != EmailFileFormat.Mbox) {
            MboxReceivedTime.ApplyFromHeaders(result.Document);
            return result;
        }
        result.Dispose();
        messageStream.Position = 0;
        // The rare headerless path uses the established bounded plain-body recovery contract.
        return ReadEntryMessage(reader, EmailByteReader.ReadAll(messageStream, options.MaxInputBytes, cancellationToken),
            options, cancellationToken);
    }

    private static bool RequiresHeaderlessFallback(EmailReadResult result) =>
        result.Document.Format == EmailFileFormat.Unknown &&
        result.Diagnostics.Any(diagnostic => diagnostic.Code == "EMAIL_FORMAT_UNKNOWN");

    internal static EmailReadResult ReadEntryMessage(EmailDocumentReader reader, byte[] messageBytes,
        EmailLoadOptions options, CancellationToken cancellationToken) {
        // The limit covers the whole entry, including separators that are skipped below.
        if (messageBytes.LongLength > options.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), messageBytes.LongLength, options.MaxInputBytes);
        }
        int headerStart = 0;
        while (StartsWith(messageBytes, headerStart, "From ")) {
            while (headerStart < messageBytes.Length && messageBytes[headerStart] != '\r' && messageBytes[headerStart] != '\n') headerStart++;
            headerStart = SkipLineEnding(messageBytes, headerStart);
        }
        EmailReadResult result = reader.ReadDocument(headerStart == 0 ? messageBytes :
            EmailBinary.Slice(messageBytes, headerStart, messageBytes.Length - headerStart), cancellationToken);
        if (!RequiresHeaderlessFallback(result)) {
            MboxReceivedTime.ApplyFromHeaders(result.Document);
            if (headerStart == 0) return result;
            // Forwarding tools leave an earlier separator above the headers. It would make the message look like a mailbox.
            var reported = new List<EmailDiagnostic>(result.Diagnostics) {
                new EmailDiagnostic("EMAIL_MBOX_SEPARATOR_REPEATED",
                    "An mbox separator above the message headers was skipped.", OfficeDiagnosticSeverity.Warning)
            };
            return new EmailReadResult(result.Document, reported.AsReadOnly(), messageBytes.LongLength,
                processingBudget: result.ProcessingBudget);
        }
        // Without headers after it, a leading "From " line is the first line of the body.

        var diagnostics = result.Diagnostics
            .Where(diagnostic => diagnostic.Code != "EMAIL_FORMAT_UNKNOWN")
            .ToList();
        diagnostics.Add(new EmailDiagnostic("EMAIL_MBOX_MESSAGE_HEADERS_MISSING",
            "An mbox entry without recognizable message headers was retained as a plain MIME body.",
            OfficeDiagnosticSeverity.Warning));
        byte[] mimeBody = new byte[messageBytes.Length + 2];
        mimeBody[0] = (byte)'\r';
        mimeBody[1] = (byte)'\n';
        Buffer.BlockCopy(messageBytes, 0, mimeBody, 2, messageBytes.Length);
        result.Dispose();
        var budget = new EmailProcessingBudget(options);
        budget.CountInput(messageBytes.LongLength);
        EmailDocument document = MimeParser.Parse(mimeBody, options, diagnostics, cancellationToken, budget);
        return new EmailReadResult(document, diagnostics.AsReadOnly(), messageBytes.LongLength,
            processingBudget: budget.Snapshot());
    }

    /// <summary>
    /// Start of the message in an entry whose separator is already gone. Forwarding tools leave earlier separators above
    /// the headers, with a date. Any other leading "From " line, and one without a message after it, can be the first line of
    /// the body and stays.
    /// </summary>
    internal static int FindMessageStart(byte[] message, int length) {
        int start = 0;
        while (start + 5 <= length && StartsWith(message, start, "From ")) {
            int lineEnd = start;
            while (lineEnd < length && message[lineEnd] != '\r' && message[lineEnd] != '\n') lineEnd++;
            if (!IsDatedEnvelope(Encoding.ASCII.GetString(message, start, lineEnd - start))) return 0;
            start = lineEnd;
            if (start < length && message[start] == '\r') start++;
            if (start < length && message[start] == '\n') start++;
        }
        // A calendar or contact file starts with a line that otherwise reads as a header.
        return start == 0 || MboxFraming.IsHeaderField(message, start, length) &&
            EmailDocumentReader.DetectFormat(EmailBinary.Slice(message, start, length - start)) == EmailFileFormat.Eml ? start : 0;
    }

    private static bool HasUtf8Bom(byte[] data) => data.Length >= 3 &&
        data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF;

    private static int SkipLineEnding(byte[] data, int position) {
        if (position < data.Length && data[position] == '\r') position++;
        if (position < data.Length && data[position] == '\n') position++;
        return position;
    }

    private sealed class Envelope {
        internal Envelope(int lineStart, int messageStart, string rawLine, string? sender, DateTimeOffset? date) {
            LineStart = lineStart; MessageStart = messageStart; RawLine = rawLine; Sender = sender; Date = date;
        }
        internal int LineStart { get; }
        internal int MessageStart { get; }
        internal string RawLine { get; }
        internal string? Sender { get; }
        internal DateTimeOffset? Date { get; }
        /// <summary>End of the body that a usable Content-Length declares, or -1.</summary>
        internal int BodyEnd { get; set; } = -1;
        internal bool HasUnescapedSeparator { get; set; }
    }
}
