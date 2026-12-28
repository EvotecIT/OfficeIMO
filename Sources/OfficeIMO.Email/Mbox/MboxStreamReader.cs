namespace OfficeIMO.Email;

internal static class MboxStreamReader {
    internal static IEnumerable<EmailMailboxEntryReadResult> Read(Stream stream, EmailMailboxLoadOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The stream must be readable.", nameof(stream));
        return Enumerate(stream, options, singleEntry: false, cancellationToken);
    }

    /// <summary>Reads a range that an earlier enumeration already established as one complete entry.</summary>
    internal static EmailMailboxEntryReadResult ReadEntry(Stream stream, EmailMailboxLoadOptions options,
        CancellationToken cancellationToken) => Enumerate(stream, options, singleEntry: true, cancellationToken).Single();

    private static IEnumerable<EmailMailboxEntryReadResult> Enumerate(Stream stream,
        EmailMailboxLoadOptions options, bool singleEntry, CancellationToken cancellationToken) {
        long originalPosition = stream.CanSeek ? stream.Position : 0;
        if (stream.CanSeek) stream.Position = 0;
        long totalBytes = 0;
        int messageCount = 0;
        Envelope? envelope = null;
        var message = new MemoryStream();
        long entryBytes = 0;
        bool inHeaders = false;
        byte[]? tail = null;
        using var source = new MboxByteSource(stream);
        try {
            while (TryReadLine(source, cancellationToken, totalBytes, message.Length,
                       envelope != null, options, out byte[] line, out byte[] ending)) {
                long lineBytes = checked(line.LongLength + ending.LongLength);
                totalBytes = checked(totalBytes + lineBytes);
                if (totalBytes > options.MaxInputBytes) {
                    throw EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxInputBytes),
                        totalBytes, options.MaxInputBytes);
                }

                byte[] envelopeLine = envelope == null && messageCount == 0 && totalBytes == lineBytes && MboxFraming.HasUtf8Bom(line)
                    ? Slice(line, 3)
                    : line;
                bool fromLine = MboxFraming.IsFromLine(envelopeLine, 0, envelopeLine.Length);
                bool insideBody = envelope != null && message.Length < envelope.BodyEnd;
                if (fromLine && (envelope == null || !singleEntry && MboxFraming.StartsNextMessage(envelopeLine, 0,
                        envelopeLine.Length, options.MboxVariant, insideBody, envelope.BodyEnd >= 0 && !insideBody,
                        () => PrecedesHeader(source, (int)Math.Min(Math.Min(options.LoadOptions.MaxHeaderBytes, options.LoadOptions.MaxInputBytes),
                            options.MaxInputBytes - totalBytes), cancellationToken)))) {
                    if (envelope != null) {
                        if (insideBody) envelope.BodyEnd = -1;
                        yield return ParseEntry(message.ToArray(), envelope, entryBytes, options, cancellationToken);
                        message.Dispose();
                        message = new MemoryStream();
                    } else if (totalBytes != lineBytes) {
                        throw new InvalidDataException(
                            "EMAIL_MBOX_ENVELOPE_MISSING: The mailbox does not begin with an mbox From separator.");
                    }

                    messageCount++;
                    if (messageCount > options.MaxItems) {
                        throw EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxItems),
                            messageCount, options.MaxItems);
                    }
                    string rawLine = Encoding.ASCII.GetString(envelopeLine);
                    EmailMailboxReader.ParseEnvelope(rawLine, out string? sender, out DateTimeOffset? date);
                    envelope = new Envelope(rawLine, sender, date);
                    entryBytes = lineBytes;
                    inHeaders = MboxFraming.UsesLength(options.MboxVariant);
                    continue;
                }

                if (envelope == null) {
                    throw new InvalidDataException(
                        "EMAIL_MBOX_ENVELOPE_MISSING: The mailbox does not begin with an mbox From separator.");
                }
                long messageLength = checked(message.Length + lineBytes);
                if (messageLength > options.LoadOptions.MaxInputBytes) {
                    throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), messageLength,
                        options.LoadOptions.MaxInputBytes);
                }
                message.Write(line, 0, line.Length);
                message.Write(ending, 0, ending.Length);
                entryBytes = checked(entryBytes + lineBytes);
                if (fromLine) envelope.HasUnescapedSeparator |= insideBody;
                if (inHeaders && line.Length == 0) {
                    inHeaders = false;
                    long length = MboxFraming.ReadLength(message.GetBuffer(), 0, (int)message.Length);
                    // A length past the message limit is still checked, so the limit is reported instead of cutting the message at a
                    // line inside it. A forward-only stream moves to a temporary file for that rather than into memory.
                    bool fitsInput = length <= options.MaxInputBytes - totalBytes;
                    if (length > options.LoadOptions.MaxInputBytes - message.Length && fitsInput) {
                        source.MakeSeekable(options.MaxInputBytes - totalBytes, cancellationToken);
                    }
                    if (length >= 0 && (source.CanSeek || fitsInput)) {
                        tail ??= new byte[MboxFraming.TailLength + 1];
                        int offset = length == 0 ? 0 : 1;
                        int count = source.Peek(length - offset, tail, cancellationToken);
                        if (count >= offset && MboxFraming.EndsMessage(tail, offset, count - offset,
                                offset == 0 || tail[0] == '\n' || tail[0] == '\r')) envelope.BodyEnd = message.Length + length;
                    }
                }
            }

            if (envelope == null) {
                if (totalBytes == 0) yield break;
                throw new InvalidDataException(
                    "EMAIL_MBOX_ENVELOPE_MISSING: The mailbox does not begin with an mbox From separator.");
            }
            yield return ParseEntry(message.ToArray(), envelope, entryBytes, options, cancellationToken);
        } finally {
            message.Dispose();
            if (stream.CanSeek) stream.Position = originalPosition;
        }
    }

    private static bool PrecedesHeader(MboxByteSource source, int maximumLength, CancellationToken cancellationToken) {
        for (int length = Math.Min(256, maximumLength); ; length = (int)Math.Min(maximumLength, length * 2L)) {
            var next = new byte[length];
            int count = Math.Max(0, source.Peek(0, next, cancellationToken));
            // Only a name that fills the buffer needs more of the line.
            if (count < length || length >= maximumLength || Array.FindIndex(next, value => value <= 32 || value == ':') is >= 0 and var end && end < length - 2) {
                return MboxFraming.IsHeaderField(next, 0, count);
            }
        }
    }

    private static EmailMailboxEntryReadResult ParseEntry(byte[] messageBytes, Envelope envelope, long bytesRead,
        EmailMailboxLoadOptions options, CancellationToken cancellationToken) {
        bool framed = envelope.BodyEnd >= 0;
        // Only line endings can follow the declared body.
        int end = framed ? (int)Math.Min(messageBytes.LongLength, envelope.BodyEnd)
            : MboxFraming.TrimSeparatingLine(messageBytes, 0, messageBytes.Length);
        if (end < messageBytes.Length) Array.Resize(ref messageBytes, end);
        MboxVariant variant = MboxFraming.ResolveVariant(options.MboxVariant, messageBytes,
            framed && envelope.HasUnescapedSeparator, cancellationToken);
        byte[] unescaped = EmailMailboxReader.UnescapeOwnedMessage(messageBytes, variant, cancellationToken);
        var reader = new EmailDocumentReader(options.LoadOptions);
        EmailReadResult message = EmailMailboxReader.ReadEntryMessage(
            reader, unescaped, options.LoadOptions, cancellationToken);
        var entry = new EmailMailboxEntry(message.Document) {
            EnvelopeSender = envelope.Sender,
            EnvelopeDate = envelope.Date,
            RawFromLine = envelope.RawLine
        };
        IReadOnlyList<EmailDiagnostic> diagnostics = message.Diagnostics;
        if (!framed && MboxFraming.RequiresLength(options.MboxVariant)) {
            diagnostics = new List<EmailDiagnostic>(diagnostics) { MboxFraming.CreateLengthDiagnostic() }.AsReadOnly();
        }
        return new EmailMailboxEntryReadResult(entry, diagnostics, bytesRead);
    }

    private static bool TryReadLine(MboxByteSource source, CancellationToken cancellationToken,
        long totalBytes, long messageBytes, bool hasEnvelope, EmailMailboxLoadOptions options,
        out byte[] line, out byte[] ending) {
        using (var content = new MemoryStream()) {
            int current;
            bool couldBeEnvelope = true;
            while ((current = source.Read()) >= 0) {
                cancellationToken.ThrowIfCancellationRequested();
                if (current == '\n') {
                    bool envelopeCandidate = couldBeEnvelope && content.Length >= 5;
                    EnsureLineWithinLimits(content.Length + 1, envelopeCandidate, totalBytes, messageBytes,
                        hasEnvelope, options);
                    line = content.ToArray();
                    if (line.Length > 0 && line[line.Length - 1] == '\r') {
                        Array.Resize(ref line, line.Length - 1);
                        ending = new byte[] { (byte)'\r', (byte)'\n' };
                    } else ending = new byte[] { (byte)'\n' };
                    return true;
                }
                if (current == '\r') {
                    int next = source.Read();
                    if (next == '\n') {
                        bool envelopeCandidate = couldBeEnvelope && content.Length >= 5;
                        EnsureLineWithinLimits(content.Length + 2, envelopeCandidate, totalBytes, messageBytes,
                            hasEnvelope, options);
                        line = content.ToArray();
                        ending = new byte[] { (byte)'\r', (byte)'\n' };
                        return true;
                    }
                    bool bareEnvelopeCandidate = couldBeEnvelope && content.Length >= 5;
                    EnsureLineWithinLimits(content.Length + 1, bareEnvelopeCandidate, totalBytes, messageBytes,
                        hasEnvelope, options);
                    line = content.ToArray();
                    ending = new byte[] { (byte)'\r' };
                    source.Unread(next);
                    return true;
                }
                if (couldBeEnvelope && content.Length < 5 &&
                    current != "From "[(int)content.Length]) couldBeEnvelope = false;
                EnsureLineWithinLimits(content.Length + 1, couldBeEnvelope, totalBytes, messageBytes,
                    hasEnvelope, options);
                content.WriteByte((byte)current);
            }
            if (content.Length == 0) {
                line = Array.Empty<byte>();
                ending = Array.Empty<byte>();
                return false;
            }
            EnsureLineWithinLimits(content.Length, couldBeEnvelope && content.Length >= 5, totalBytes,
                messageBytes, hasEnvelope, options);
            line = content.ToArray();
            ending = Array.Empty<byte>();
            return true;
        }
    }

    private static void EnsureLineWithinLimits(long lineBytes, bool couldBeEnvelope, long totalBytes,
        long messageBytes, bool hasEnvelope, EmailMailboxLoadOptions options) {
        long aggregateLength = checked(totalBytes + lineBytes);
        if (aggregateLength > options.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxInputBytes),
                aggregateLength, options.MaxInputBytes);
        }
        if (couldBeEnvelope) {
            if (lineBytes > options.LoadOptions.MaxInputBytes) {
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), lineBytes,
                    options.LoadOptions.MaxInputBytes);
            }
            return;
        }
        if (!hasEnvelope) return;
        long messageLength = checked(messageBytes + lineBytes);
        if (messageLength > options.LoadOptions.MaxInputBytes) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), messageLength,
                options.LoadOptions.MaxInputBytes);
        }
    }

    private static byte[] Slice(byte[] data, int offset) {
        var result = new byte[data.Length - offset];
        Buffer.BlockCopy(data, offset, result, 0, result.Length);
        return result;
    }

    private sealed class Envelope {
        internal Envelope(string rawLine, string? sender, DateTimeOffset? date) {
            RawLine = rawLine; Sender = sender; Date = date;
        }
        internal string RawLine { get; }
        internal string? Sender { get; }
        internal DateTimeOffset? Date { get; }
        /// <summary>Message bytes up to the end of the body that a usable Content-Length declares, or -1.</summary>
        internal long BodyEnd { get; set; } = -1;
        internal bool HasUnescapedSeparator { get; set; }
    }
}
