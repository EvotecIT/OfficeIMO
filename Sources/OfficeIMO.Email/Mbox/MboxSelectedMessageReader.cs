using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Spools one indexed mbox entry without materializing its encoded MIME or decoded attachments.</summary>
internal static class MboxSelectedMessageReader {
    internal static EmailReadResult Read(Stream input, EmailMailboxLoadOptions options,
        CancellationToken cancellationToken, out EmailMailboxEntry entry) {
        using BufferedStream buffered = OpenMessage(input, options, cancellationToken, out string envelope, out long length, out bool framed);
        MboxVariant variant = ResolveVariant(buffered, length, framed, options, cancellationToken);
        using FileStream spool = OfficeTemporaryFile.Create("OfficeIMO.Email.Mbox.", ".eml", FileOptions.SequentialScan, out _);
        using (var output = new BufferedStream(spool, 64 * 1024)) {
            Unescape(buffered, length, output, variant, cancellationToken);
            output.Flush();
            output.Position = 0;
            EmailReadResult result = EmailMailboxReader.ReadEntryMessage(new EmailDocumentReader(options.LoadOptions),
                output, options.LoadOptions, cancellationToken);
            EmailMailboxReader.ParseEnvelope(envelope, out string? sender, out DateTimeOffset? date);
            entry = new EmailMailboxEntry(result.Document) { EnvelopeSender = sender, EnvelopeDate = date, RawFromLine = envelope };
            return result;
        }
    }

    /// <summary>Returns the bytes of one message without its separator, the escaping and the blank line of the mailbox.</summary>
    internal static byte[] ReadBytes(Stream input, EmailMailboxLoadOptions options, CancellationToken cancellationToken) {
        using BufferedStream buffered = OpenMessage(input, options, cancellationToken, out _, out long length, out bool framed);
        if (length > int.MaxValue) throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), length, int.MaxValue);
        long content = buffered.Position;
        var message = new byte[(int)length];
        int end = 0;
        while (end < message.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = buffered.Read(message, end, Math.Min(message.Length - end, 1024 * 1024));
            if (read == 0) break;
            end += read;
        }
        if (HasQuotedLine(message, end)) {
            buffered.Position = content;
            MboxVariant variant = ResolveVariant(buffered, length, framed, options, cancellationToken);
            // Removing the escaping never makes a message longer.
            using var output = new MemoryStream(message);
            Unescape(buffered, length, output, variant, cancellationToken);
            end = (int)output.Position;
        }
        int start = EmailMailboxReader.FindMessageStart(message, end);
        return start == 0 && end == message.Length ? message : EmailBinary.Slice(message, start, end - start);
    }

    // Only a line that starts with '>' can be escaped.
    private static bool HasQuotedLine(byte[] message, int length) {
        for (int index = 0; index < length; index++) {
            index = Array.IndexOf(message, (byte)'>', index, length - index);
            if (index < 0) return false;
            if (index == 0 || message[index - 1] is (byte)'\n' or (byte)'\r') return true;
        }
        return false;
    }

    /// <summary>Finds the escaping of the message at the position of the stream, which stays there.</summary>
    private static MboxVariant ResolveVariant(Stream input, long length, bool framed, EmailMailboxLoadOptions options, CancellationToken cancellationToken) {
        if (options.MboxVariant != MboxVariant.Auto) return options.MboxVariant;
        long start = input.Position;
        MboxVariant variant = DetectVariant(input, length, framed, cancellationToken);
        input.Position = start;
        return variant;
    }

    /// <summary>Finds the end of the message, and leaves the stream after its separator.</summary>
    private static BufferedStream OpenMessage(Stream input, EmailMailboxLoadOptions options,
        CancellationToken cancellationToken, out string envelope, out long messageLength, out bool framed) {
        if (input.Length > options.MaxInputBytes)
            throw EmailLimit.Exceeded(nameof(EmailMailboxLoadOptions.MaxInputBytes), input.Length, options.MaxInputBytes);
        var buffered = new BufferedStream(input, (int)Math.Max(1, Math.Min(input.Length, 64 * 1024)));
        buffered.Position = 0;
        envelope = ReadEnvelope(buffered, options.LoadOptions.MaxHeaderBytes, cancellationToken);
        long start = buffered.Position;
        long length = buffered.Length - start;
        if (length > options.LoadOptions.MaxInputBytes)
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), length, options.LoadOptions.MaxInputBytes);
        long bodyEnd = MboxFraming.UsesLength(options.MboxVariant)
            ? FindBodyEnd(buffered, options.LoadOptions.MaxHeaderBytes, cancellationToken) : -1;
        // Indexing already reported an unusable Content-Length for this entry.
        long end = bodyEnd >= 0 ? bodyEnd : FindEntryEnd(buffered, start);
        framed = bodyEnd >= 0;
        buffered.Position = start;
        messageLength = end - start;
        return buffered;
    }

    private static long FindEntryEnd(Stream input, long start) {
        // Two line endings are enough to recognize the blank line.
        var tail = new byte[(int)Math.Min(4, input.Length - start)];
        input.Position = input.Length - tail.Length;
        int read = 0;
        while (read < tail.Length) {
            int count = input.Read(tail, read, tail.Length - read);
            if (count == 0) return input.Length;
            read += count;
        }
        return input.Length - tail.Length + MboxFraming.TrimSeparatingLine(tail, 0, tail.Length);
    }

    private static string ReadEnvelope(Stream input, int maximum, CancellationToken cancellationToken) {
        using var line = new MemoryStream();
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int value = input.ReadByte();
            if (value < 0 || value == '\n') break;
            if (value == '\r') {
                int next = input.ReadByte();
                if (next >= 0 && next != '\n') input.Position--;
                break;
            }
            if (line.Length >= maximum)
                throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxHeaderBytes), line.Length + 1, maximum);
            line.WriteByte((byte)value);
        }
        byte[] bytes = line.ToArray();
        int offset = bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF ? 3 : 0;
        string raw = Encoding.ASCII.GetString(bytes, offset, bytes.Length - offset);
        if (!raw.StartsWith("From ", StringComparison.Ordinal))
            throw new InvalidDataException("EMAIL_MBOX_ENVELOPE_MISSING: The indexed entry no longer begins with a From separator.");
        return raw;
    }

    // Mirrors the length check made while indexing: the entry must end at most two line endings after the declared body.
    private static long FindBodyEnd(Stream input, int maximumHeaderBytes, CancellationToken cancellationToken) {
        using var headers = new MemoryStream();
        bool lineStart = true;
        int value;
        while ((value = input.ReadByte()) >= 0) {
            if ((headers.Length & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (value == '\r' || value == '\n') {
                if (value == '\r') {
                    int next = input.ReadByte();
                    if (next >= 0 && next != '\n') input.Position--;
                }
                if (lineStart) {
                    long length = MboxFraming.ReadLength(headers.GetBuffer(), 0, (int)headers.Length);
                    long bodyStart = input.Position;
                    if (length < 0 || length > input.Length - bodyStart) return -1;
                    input.Position = bodyStart + length;
                    var tail = new byte[MboxFraming.TailLength];
                    int count = 0;
                    while (count < tail.Length && (value = input.ReadByte()) >= 0) tail[count++] = (byte)value;
                    return MboxFraming.EndsMessage(tail, 0, count, precededByLineEnding: false) ? bodyStart + length : -1;
                }
                headers.WriteByte((byte)'\n');
                lineStart = true;
            } else {
                if (headers.Length >= maximumHeaderBytes) return -1;
                headers.WriteByte((byte)value);
                lineStart = false;
            }
        }
        return -1;
    }

    private static MboxVariant DetectVariant(Stream input, long length, bool framed, CancellationToken cancellationToken) {
        long visited = 0;
        long angles = 0;
        int matched = 0;
        bool prefix = true;
        bool rd = false;
        int value;
        while (length-- > 0 && (value = input.ReadByte()) >= 0) {
            if ((visited++ & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (value == '\r' || value == '\n') { angles = 0; matched = 0; prefix = true; }
            else if (prefix && matched == 0 && value == '>') angles++;
            else if (prefix && angles != 1 && value == "From "[matched]) {
                if (++matched < 5) continue;
                prefix = false;
                if (angles > 1) rd = true;
                // An unescaped line inside a declared body means that nothing in it was escaped.
                else if (framed) return MboxVariant.Mboxcl2;
                if (rd && !framed) return MboxVariant.Mboxrd;
            } else prefix = false;
        }
        return rd ? MboxVariant.Mboxrd : MboxVariant.Mboxo;
    }

    private static void Unescape(Stream input, long length, Stream output, MboxVariant variant, CancellationToken cancellationToken) {
        int Next() => length-- > 0 ? input.ReadByte() : -1;
        bool lineStart = true;
        long visited = 0;
        byte[] prefix = new byte[5];
        byte[] anglesBuffer = new byte[4096];
        for (int index = 0; index < anglesBuffer.Length; index++) anglesBuffer[index] = (byte)'>';
        int value;
        while ((value = Next()) >= 0) {
            if ((visited++ & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (lineStart && value == '>' && variant != MboxVariant.Mboxcl2) {
                long angles = 1;
                while ((value = Next()) == '>') {
                    if ((visited++ & 0xFFFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                    angles++;
                }
                int captured = 0;
                while (value >= 0 && captured < prefix.Length) {
                    prefix[captured++] = (byte)value;
                    if (value == '\r' || value == '\n' || captured == prefix.Length) break;
                    value = Next();
                }
                bool from = captured == 5;
                for (int index = 0; from && index < 5; index++) from = prefix[index] == "From "[index];
                if (from && (angles == 1 || variant == MboxVariant.Mboxrd)) angles--;
                while (angles > 0) {
                    cancellationToken.ThrowIfCancellationRequested();
                    int count = (int)Math.Min(angles, anglesBuffer.Length);
                    output.Write(anglesBuffer, 0, count);
                    angles -= count;
                }
                output.Write(prefix, 0, captured);
                lineStart = captured > 0 && (prefix[captured - 1] == '\r' || prefix[captured - 1] == '\n');
            } else {
                output.WriteByte((byte)value);
                lineStart = value == '\r' || value == '\n';
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
    }
}
