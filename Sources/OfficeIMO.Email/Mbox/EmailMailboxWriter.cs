using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

/// <summary>Writes mboxo, mboxrd, mboxcl or mboxcl2 mailboxes one entry at a time. Use <see cref="EmailMailbox.Save(string, EmailMailboxSaveOptions?, CancellationToken)"/> to save a whole mailbox.</summary>
internal sealed class EmailMailboxWriter {
    private static readonly EmailMailboxReader _thunderbirdFrameReader = new EmailMailboxReader(
        new EmailMailboxLoadOptions { MboxVariant = MboxVariant.Mboxrd, MaxItems = 1 });
    private const string ContentChanged = "EMAIL_MBOX_CONTENT_CHANGED";
    private const string ThunderbirdStatus = "X-Mozilla-Status";
    private const string ThunderbirdStatus2 = "X-Mozilla-Status2";
    private readonly EmailMailboxSaveOptions _options;

    /// <summary>Creates a writer with the default mboxrd policy.</summary>
    public EmailMailboxWriter() : this(new EmailMailboxSaveOptions()) { }

    /// <summary>Creates a writer that works on its own validated copy of the options.</summary>
    public EmailMailboxWriter(EmailMailboxSaveOptions options) {
        ArgumentNullException.ThrowIfNull(options);
        _options = EmailMailboxSaveOptions.Snapshot(options);
        _options.MessageOptions.EncodesQuotedFromLines = TakesQuotedFromForEscape(_options.MboxVariant);
        _options.MessageOptions.EncodesLineEnds = true;
    }

    /// <summary>A copy of the settings this writer uses.</summary>
    public EmailMailboxSaveOptions Options => _options.Clone();

    /// <summary>Writes a mailbox to a file.</summary>
    internal EmailSaveReport Write(EmailMailbox mailbox, string filePath) {
        ArgumentNullException.ThrowIfNull(filePath);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, nameof(_options.FileConflict), filePath);
        byte[] bytes = ToBytes(mailbox, out EmailSaveReport result, CancellationToken.None);
        if (result.HasErrors && bytes.Length == 0) return result;
        OfficeFileCommit.WriteAllBytes(filePath, bytes, conflict);
        return Completed(result, mailbox.Messages.Count, Path.GetFullPath(filePath));
    }

    /// <summary>Writes a mailbox to a stream without closing it.</summary>
    internal EmailSaveReport Write(EmailMailbox mailbox, Stream stream) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        byte[] bytes = ToBytes(mailbox, out EmailSaveReport result, CancellationToken.None);
        if (result.HasErrors && bytes.Length == 0) return result;
        OfficeStreamWriter.WriteAllBytes(stream, bytes);
        return Completed(result, mailbox.Messages.Count);
    }

    /// <summary>Writes a mailbox to memory.</summary>
    internal byte[] ToBytes(EmailMailbox mailbox) {
        return OfficeReportDelivery.Run(_options, (out OfficeConversionReport report) => {
            byte[] bytes = ToBytes(mailbox, out EmailSaveReport result, CancellationToken.None);
            result.ThrowIfFailed("The mailbox could not be serialized");
            report = Completed(result, mailbox.Messages.Count);
            return bytes;
        });
    }

    /// <summary>
    /// Writes an entry sequence as a complete mailbox to a caller-owned stream while retaining at most one serialized message.
    /// A stream that can seek holds only these entries afterwards and is rewound. When a limit, an error or the enumeration stops
    /// the write, it keeps its old content; a stream that cannot seek keeps the entries already written.
    /// </summary>
    public EmailSaveReport WriteEntries(IEnumerable<EmailMailboxEntry> entries, Stream stream,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(entries);
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        EmailSaveReport? result = null;
        try {
            OfficeStreamWriter.Write(stream, output => {
                result = AppendEntries(entries, output, cancellationToken);
                if (result.LossDisposition == EmailConversionLossDisposition.Blocked) throw new BlockedWriteException();
            }, cancellationToken);
        } catch (BlockedWriteException) {
            return stream.CanSeek ? CreateMailboxResult(0, result!.NativeDiagnostics.ToList(), blocked: true, hasAcceptedLoss: false) : result!;
        }
        return result!;
    }

    // Makes the stream writer drop a mailbox that stopped at a blocked message.
    private sealed class BlockedWriteException : Exception { }

    /// <summary>Adds entries at the current position of a stream that already holds earlier entries.</summary>
    internal EmailSaveReport AppendEntries(IEnumerable<EmailMailboxEntry> entries, Stream stream, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailDiagnostic>();
        bool hasAcceptedLoss = false;
        long bytesWritten = 0;
        int index = 0;
        foreach (EmailMailboxEntry entry in entries) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] bytes = SerializeEntry(entry, index, diagnostics, cancellationToken,
                ref hasAcceptedLoss);
            if (bytes.Length == 0 && diagnostics.Any(diagnostic =>
                diagnostic.Severity == OfficeDiagnosticSeverity.Error)) {
                return CreateMailboxResult(bytesWritten, diagnostics, blocked: true,
                    hasAcceptedLoss);
            }
            long next = checked(bytesWritten + bytes.LongLength);
            if (next > _options.MaxOutputBytes)
                throw EmailLimit.Exceeded(nameof(EmailMailboxSaveOptions.MaxOutputBytes), next, _options.MaxOutputBytes);
            stream.Write(bytes, 0, bytes.Length);
            bytesWritten = next;
            index++;
            ReportMessage(index, null, bytesWritten);
        }
        return Completed(CreateMailboxResult(bytesWritten, diagnostics, blocked: false, hasAcceptedLoss, index), index);
    }

    internal EmailSaveReport WriteThunderbirdEntry(EmailMailboxEntry entry, Stream stream, int flags,
        CancellationToken cancellationToken, out string frameFingerprint) {
        var diagnostics = new List<EmailDiagnostic>();
        bool hasAcceptedLoss = false;
        byte[] headers = Encoding.ASCII.GetBytes(string.Concat(ThunderbirdStatus, ": ",
            (flags & 0xFFFF).ToString("X4", CultureInfo.InvariantCulture), "\n", ThunderbirdStatus2, ": ",
            (flags & ~0xFFFF).ToString("X8", CultureInfo.InvariantCulture), "\n"));
        byte[] bytes = SerializeEntry(entry, 0, diagnostics, cancellationToken, ref hasAcceptedLoss,
            leadingHeaders: headers);
        frameFingerprint = bytes.Length == 0 ? string.Empty : EmailHashing.ComputeSha256HexLower(bytes);
        if (bytes.Length != 0) {
            // A frame must satisfy the same per-message MIME limits as the staged bundle reader.
            EmailMailboxReadResult reopened = _thunderbirdFrameReader.Read(bytes, cancellationToken);
            if (reopened.Mailbox.Messages.Count != 1 ||
                reopened.Diagnostics.Any(static diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error))
                throw new InvalidDataException("A written frame could not be reopened as a complete mailbox message.");
            stream.Write(bytes, 0, bytes.Length);
        }
        return CreateMailboxResult(bytes.Length, diagnostics, bytes.Length == 0, hasAcceptedLoss);
    }

    /// <summary>Asynchronously writes a mailbox file.</summary>
    internal async Task<EmailSaveReport> WriteAsync(EmailMailbox mailbox, string filePath,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(filePath);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(_options.FileConflict, nameof(_options.FileConflict), filePath);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = ToBytes(mailbox, out EmailSaveReport result, cancellationToken);
        if (result.HasErrors && bytes.Length == 0) return result;
        await OfficeFileCommit.WriteAllBytesAsync(filePath, bytes, conflict, cancellationToken)
            .ConfigureAwait(false);
        return Completed(result, mailbox.Messages.Count, Path.GetFullPath(filePath));
    }

    /// <summary>Asynchronously writes a mailbox without closing the stream.</summary>
    internal async Task<EmailSaveReport> WriteAsync(EmailMailbox mailbox, Stream stream,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanWrite) throw new ArgumentException("The stream must be writable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = ToBytes(mailbox, out EmailSaveReport result, cancellationToken);
        if (result.HasErrors && bytes.Length == 0) return result;
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        return Completed(result, mailbox.Messages.Count);
    }

    private void ReportMessage(int count, int? total, long bytes) =>
        _options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, count, total, completedBytes: bytes));

    internal EmailSaveReport Completed(EmailSaveReport result, int count, string? path = null) {
        _options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, count, count, destinationPath: path,
            completedBytes: result.BytesWritten));
        return result.At(path);
    }

    internal byte[] ToBytes(EmailMailbox mailbox, out EmailSaveReport result, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(mailbox);
        cancellationToken.ThrowIfCancellationRequested();
        var diagnostics = new List<EmailDiagnostic>();
        bool hasAcceptedLoss = false;
        var messageWriter = new EmailDocumentWriter(_options.MessageOptions);
        using (EmailBoundedMemoryStream output = new EmailBoundedMemoryStream(
                   Math.Min(_options.MaxOutputBytes, int.MaxValue))) {
            for (int index = 0; index < mailbox.Messages.Count; index++) {
                cancellationToken.ThrowIfCancellationRequested();
                byte[] entry = SerializeEntry(mailbox.Messages[index], index, diagnostics, cancellationToken,
                    ref hasAcceptedLoss, messageWriter);
                if (entry.Length == 0 && diagnostics.Any(diagnostic =>
                    diagnostic.Severity == OfficeDiagnosticSeverity.Error)) {
                    result = CreateMailboxResult(0, diagnostics, blocked: true,
                        hasAcceptedLoss);
                    return Array.Empty<byte>();
                }
                output.Write(entry, 0, entry.Length);
                ReportMessage(index + 1, mailbox.Messages.Count, output.Length);
            }
            byte[] bytes = output.ToArray();
            cancellationToken.ThrowIfCancellationRequested();
            result = CreateMailboxResult(bytes.LongLength, diagnostics, blocked: false,
                hasAcceptedLoss, mailbox.Messages.Count);
            return bytes;
        }
    }

    private static EmailSaveReport CreateMailboxResult(long bytesWritten,
        List<EmailDiagnostic> diagnostics, bool blocked, bool hasAcceptedLoss, long messages = 1) => new EmailSaveReport(
            bytesWritten, EmailFileFormat.Mbox, EmailFileFormat.Mbox, diagnostics.AsReadOnly(),
            blocked ? EmailArtifactSourceSelection.None : EmailArtifactSourceSelection.Regenerated,
            blocked
                ? EmailConversionLossDisposition.Blocked
                : hasAcceptedLoss || diagnostics.Any(item =>
                    item.HasEstablishedLoss ||
                    item.Severity == OfficeDiagnosticSeverity.Error)
                    ? EmailConversionLossDisposition.Accepted
                    : EmailConversionLossDisposition.None,
            EmailAttachmentContentLifetime.OperationScoped, messages);

    private byte[] SerializeEntry(EmailMailboxEntry entry, int index, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, ref bool hasAcceptedLoss,
        EmailDocumentWriter? existingWriter = null, byte[]? leadingHeaders = null) {
        bool isProtected = entry.Document.Protection.IsProtected;
        byte[] eml = WriteMessage(existingWriter ?? new EmailDocumentWriter(_options.MessageOptions), out EmailSaveReport messageResult);
        bool changesLines = false;
        MboxContentChange change = MboxContentChange.None;
        // A copy refused for what only the message model has is checked all the same, because a rebuilt message can keep it.
        bool isRefusedCopy = eml.Length == 0 && messageResult.HasErrors && entry.Document.StoredSource != null;
        if (isRefusedCopy) eml = entry.Document.StoredSource!;
        bool copiesSource = CheckContent();
        // In MIME a line of text ends with CRLF wherever it is stored, so a signature still matches with the LF of the mailbox.
        bool hasSignature = isProtected || entry.Document.Headers.Any(static header => EmailTransportIntegrity.IsBodySignature(header.Name.Trim()));
        if (copiesSource && !isProtected && (changesLines || change == MboxContentChange.Content || change == MboxContentChange.LineEnds && !hasSignature)) {
            // The mailbox would change this copy, and base64 keeps every byte.
            EmailSaveOptions options = _options.MessageOptions.Clone();
            options.IgnoresSource = true;
            isRefusedCopy = false;
            eml = WriteMessage(new EmailDocumentWriter(options), out messageResult);
            copiesSource = CheckContent();
        }
        if (isRefusedCopy) eml = Array.Empty<byte>();
        foreach (EmailDiagnostic diagnostic in messageResult.NativeDiagnostics) {
            diagnostics.Add(diagnostic.At(string.Concat("message[", index.ToString(CultureInfo.InvariantCulture), "]",
                    diagnostic.Location == null ? string.Empty : string.Concat("/", diagnostic.Location))));
        }
        if (messageResult.LossDisposition == EmailConversionLossDisposition.Accepted) {
            hasAcceptedLoss = true;
        }
        if (messageResult.HasErrors && eml.Length == 0) return Array.Empty<byte>();

        string location = string.Concat("message[", index.ToString(CultureInfo.InvariantCulture), "]");
        EmailSaveOptions settings = _options.MessageOptions;
        if (changesLines && isProtected) {
            if (!AcceptLoss(EmailConversionAnalyzer.CreateLossDiagnostic(settings.LossPolicy, EmailDiagnosticCodes.ProtectedContentRewrite,
                "This mbox variant cannot give back every line of the signed or encrypted message as it was, so the signature fails " +
                "verification afterwards. A message with ordinary line endings keeps it in Mboxrd and Mboxcl2.",
                location + "/protection"), ref hasAcceptedLoss)) return Array.Empty<byte>();
        } else if (change == MboxContentChange.LineEnds) {
            diagnostics.Add(new EmailDiagnostic(ContentChanged,
                "Signed or encrypted content, and an attached message that was not parsed, is stored as it is. An attached text in it reads " +
                "back with the LF line ends of the mailbox.", OfficeDiagnosticSeverity.Information, location + "/attachments"));
        } else if (change != MboxContentChange.None) {
            if (!AcceptLoss(EmailConversionAnalyzer.CreateLossDiagnostic(settings.LossPolicy, ContentChanged,
                "An mbox file ends every line with LF. That changes an attachment without base64 that cannot be encoded again, or the message " +
                "is nested too deeply to check its attachments. Mboxo and Mboxcl also change a line that starts with \">From \". " +
                "EML, Maildir and EMLX keep it.", location + "/attachments"), ref hasAcceptedLoss)) return Array.Empty<byte>();
        }

        byte[] fromBytes = CreateEnvelopeLine(entry, index, diagnostics);
        byte[] escaped = Escape(MboxContentCheck.NormalizeLineEndings(eml), _options.MboxVariant);
        byte[] declared = MboxFraming.RequiresLength(_options.MboxVariant) ? DeclareLength(escaped) : escaped;
        // A rebuilt message went through the signature policy as a whole.
        if (copiesSource && !ApplySignaturePolicy(escaped, ref declared, changesLines, leadingHeaders,
            location + "/headers", diagnostics, ref hasAcceptedLoss)) return Array.Empty<byte>();
        escaped = declared;
        bool needsLineEnding = escaped.Length == 0 || escaped[escaped.Length - 1] != '\n';
        if (leadingHeaders != null) {
            long decodedFrameBytes = escaped.LongLength + leadingHeaders.Length + (needsLineEnding ? 2 : 1);
            long maximum = EmailLoadOptions.Defaults.MaxInputBytes;
            if (decodedFrameBytes > maximum) throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxInputBytes), decodedFrameBytes, maximum);
        }
        using (var output = new MemoryStream(checked(fromBytes.Length + escaped.Length + 2 +
                   (leadingHeaders?.Length ?? 0)))) {
            output.Write(fromBytes, 0, fromBytes.Length);
            if (leadingHeaders != null) output.Write(leadingHeaders, 0, leadingHeaders.Length);
            output.Write(escaped, 0, escaped.Length);
            if (needsLineEnding) output.WriteByte((byte)'\n');
            // Readers may look for a separator only after a blank line. It ends the entry and is not part of the message.
            output.WriteByte((byte)'\n');
            cancellationToken.ThrowIfCancellationRequested();
            return output.ToArray();
        }

        byte[] WriteMessage(EmailDocumentWriter writer, out EmailSaveReport result) {
            using var output = new MemoryStream();
            result = writer.Write(entry.Document, output, EmailFileFormat.Eml);
            return output.ToArray();
        }

        // Returns whether the message is the received one, and finds out what the mailbox does to it.
        bool CheckContent() {
            bool isOriginal = isRefusedCopy || messageResult.SourceSelection is EmailArtifactSourceSelection.PreservedSource or EmailArtifactSourceSelection.PreservedSourceWithSubjectEdit;
            bool losesLines = ChangesLines(eml, _options.MboxVariant, isOriginal);
            changesLines = isOriginal && losesLines;
            // What is left in a rebuilt message comes from a part that is written as it was read.
            change = changesLines ? MboxContentChange.None : losesLines ? MboxContentChange.Content : MboxContentCheck.Find(entry.Document, eml, isOriginal, () => Restore(eml));
            return isOriginal;
        }

        bool AcceptLoss(EmailDiagnostic loss, ref bool accepted) {
            diagnostics.Add(loss);
            if (loss.Severity == OfficeDiagnosticSeverity.Error) return false;
            return accepted = true;
        }
    }

    // The message as a reader gets it back. Without a declared length a missing last line end stays added.
    private byte[] Restore(byte[] message) {
        byte[] stored = Escape(MboxContentCheck.NormalizeLineEndings(message), _options.MboxVariant);
        if (!MboxFraming.RequiresLength(_options.MboxVariant) && stored.Length != 0 && stored[stored.Length - 1] != '\n') {
            Array.Resize(ref stored, stored.Length + 1);
            stored[stored.Length - 1] = (byte)'\n';
        }
        return EmailMailboxReader.UnescapeOwnedMessage(stored, _options.MboxVariant, CancellationToken.None);
    }

    // Applies the policy when the mailbox changes a line, or adds or changes a field, that a transport signature covers.
    // Returns whether to write the message.
    private bool ApplySignaturePolicy(byte[] message, ref byte[] declared, bool changesLines, byte[]? addedHeaders, string location,
        IList<EmailDiagnostic> diagnostics, ref bool hasAcceptedLoss) {
        const string ContentLength = "Content-Length";
        if (!changesLines && addedHeaders == null && ReferenceEquals(message, declared)) return true;
        List<EmailHeader> headers = MimeHeaderEdit.Read(declared);
        var changed = new List<string>();
        if (addedHeaders != null) changed.AddRange(new[] { ThunderbirdStatus, ThunderbirdStatus2 });
        if (!ReferenceEquals(message, declared) && !Lengths(MimeHeaderEdit.Read(message)).SequenceEqual(Lengths(headers))) changed.Add(ContentLength);
        if (!changesLines && changed.Count == 0) return true;
        OfficeSignatureMutationPolicy policy = _options.MessageOptions.GetSignaturePolicy(writesMime: true);
        List<EmailHeader> invalidated;
        if (changesLines) {
            bool hasArcSignature = EmailTransportIntegrity.HasArcSignature(headers);
            invalidated = headers.Where(field => EmailTransportIntegrity.LeavesWithSignatures(field.Name.Trim(), hasArcSignature)).ToList();
        } else {
            invalidated = EmailTransportIntegrity.FindInvalidated(headers, changed, policy);
        }
        if (!invalidated.Any(static field => EmailTransportIntegrity.IsBodySignature(field.Name.Trim()))) return true;
        if (policy == OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures) {
            byte[]? edited = MimeHeaderEdit.Apply(declared, headers, new HashSet<EmailHeader>(invalidated), Array.Empty<EmailHeader>());
            // Signatures that cannot be removed are not left in the output without a word.
            if (edited == null) policy = OfficeSignatureMutationPolicy.BlockSave;
            else declared = edited;
        }
        diagnostics.Add(EmailTransportIntegrity.CreateSignatureDiagnostic(policy, location, writesMime: true));
        if (policy == OfficeSignatureMutationPolicy.BlockSave) return false;
        hasAcceptedLoss = true;
        return true;

        static IEnumerable<string> Lengths(IEnumerable<EmailHeader> fields) => fields
            .Where(static field => field.Name.Trim().Equals(ContentLength, StringComparison.OrdinalIgnoreCase)).Select(static field => field.Value.Trim());
    }

    // Replaces any Content-Length the message carried with the size of the body as it is stored.
    private static byte[] DeclareLength(byte[] message) {
        using var output = new MemoryStream(checked(message.Length + 32));
        int lineStart = 0;
        bool skipFolded = false;
        while (lineStart < message.Length && message[lineStart] != '\n') {
            int lineEnd = lineStart;
            while (lineEnd < message.Length && message[lineEnd] != '\n') lineEnd++;
            bool folded = message[lineStart] == ' ' || message[lineStart] == '\t';
            if (!folded) skipFolded = MboxFraming.TryFindFieldValue(message, lineStart, lineEnd, out _);
            if (!skipFolded) {
                output.Write(message, lineStart, lineEnd - lineStart);
                output.WriteByte((byte)'\n');
            }
            lineStart = Math.Min(lineEnd + 1, message.Length);
        }
        int bodyStart = Math.Min(lineStart + 1, message.Length);
        int length = message.Length - bodyStart;
        byte[] field = Encoding.ASCII.GetBytes(string.Concat("Content-Length: ",
            length.ToString(CultureInfo.InvariantCulture), "\n\n"));
        output.Write(field, 0, field.Length);
        output.Write(message, bodyStart, length);
        return output.ToArray();
    }

    // mbox stores every line end as a line feed, so a lone carriage return or line feed among CRLF lines is lost. Mboxo and
    // Mboxcl escape "From " but not ">From ", so a reader cannot tell which of the two a stored ">From " was.
    // A rebuilt message can mix both line ends when a part of an LF message is written as it was read. That part comes back as it was.
    private static bool ChangesLines(byte[] message, MboxVariant variant, bool isOriginal) {
        bool ambiguous = TakesQuotedFromForEscape(variant);
        bool hasPair = false, hasLineFeed = false;
        for (int start = 0; start < message.Length;) {
            ReadOnlySpan<byte> line = message.AsSpan(start);
            int lineFeed = line.IndexOf((byte)'\n');
            if (lineFeed >= 0) line = line.Slice(0, lineFeed);
            int carriageReturn = line.IndexOf((byte)'\r');
            if (carriageReturn >= 0) {
                if (lineFeed < 0 || carriageReturn != line.Length - 1) return true;
                hasPair = true;
            } else if (lineFeed >= 0) {
                hasLineFeed = true;
            }
            if (isOriginal && hasPair && hasLineFeed) return true;
            if (ambiguous && line.Length > 0 && line[0] == '>' && MboxFraming.StartsWith(message, start + 1, "From ")) return true;
            start += line.Length + 1;
        }
        return false;
    }

    private static bool TakesQuotedFromForEscape(MboxVariant variant) => variant is MboxVariant.Mboxo or MboxVariant.Mboxcl;

    private static byte[] Escape(byte[] message, MboxVariant variant) {
        if (variant == MboxVariant.Mboxcl2) return message;
        using (MemoryStream output = new MemoryStream(message.Length)) {
            int lineStart = 0;
            while (lineStart < message.Length) {
                int lineEnd = lineStart;
                while (lineEnd < message.Length && message[lineEnd] != '\n') lineEnd++;
                int position = lineStart;
                if (variant == MboxVariant.Mboxrd) while (position < lineEnd && message[position] == '>') position++;
                if (MboxFraming.StartsWith(message, position, "From ")) output.WriteByte((byte)'>');
                output.Write(message, lineStart, lineEnd - lineStart);
                if (lineEnd < message.Length) output.WriteByte((byte)'\n');
                lineStart = lineEnd + 1;
            }
            return output.ToArray();
        }
    }

    private byte[] CreateEnvelopeLine(EmailMailboxEntry entry, int index,
        ICollection<EmailDiagnostic> diagnostics) {
        bool requirePortableAddress = _options.MessageOptions.RequirePortableMailboxAddresses;
        if (!requirePortableAddress && entry.RawFromLine != null) {
            if (IsSafeEnvelopeLine(entry.RawFromLine)) {
                return Encoding.ASCII.GetBytes(string.Concat(entry.RawFromLine, "\n"));
            }
            diagnostics.Add(new EmailDiagnostic("EMAIL_MBOX_RAW_ENVELOPE_INVALID",
                "The retained mbox separator was unsafe, not ASCII or readable as text, and was regenerated from structured metadata.",
                OfficeDiagnosticSeverity.Warning,
                string.Concat("message[", index.ToString(CultureInfo.InvariantCulture), "]/envelope")));
        }

        string? sender = entry.EnvelopeSender ?? entry.Document.From?.Address;
        if (requirePortableAddress) {
            sender = NormalizePortableEnvelopeSender(entry.EnvelopeSender)
                ?? NormalizePortableEnvelopeSender(EmailSmtpAddress.SelectPortableEnvelopeAddress(
                    entry.Document.From, entry.Document.Headers, "From")?.Address)
                ?? NormalizePortableEnvelopeSender(EmailSmtpAddress.SelectPortableEnvelopeAddress(
                    entry.Document.Sender, entry.Document.Headers, "Sender")?.Address);
        }
        DateTimeOffset date = entry.EnvelopeDate ?? entry.Document.Date ?? entry.Document.ReceivedDate ??
            new DateTimeOffset(1970, 1, 1, 0, 0, 0, TimeSpan.Zero);
        return Encoding.ASCII.GetBytes(string.Concat("From ", SanitizeSender(sender ?? "MAILER-DAEMON"), " ",
            date.UtcDateTime.ToString("ddd MMM dd HH:mm:ss yyyy", CultureInfo.InvariantCulture), "\n"));
    }

    private static string? NormalizePortableEnvelopeSender(string? value) {
        string? address = EmailSmtpAddress.NormalizeValue(value);
        return address != null && address.All(character => character > ' ' && character < 0x7F) ? address : null;
    }

    private static bool IsSafeEnvelopeLine(string value) {
        if (!value.StartsWith("From ", StringComparison.Ordinal)) return false;
        foreach (char character in value) {
            if (character >= 0x7F || (character < 0x20 && character != '\t')) return false;
        }
        // Behind another message, a reader would take such a line for text of that message.
        byte[] line = Encoding.ASCII.GetBytes(value);
        return !MboxFraming.IsSentence(line, 0, line.Length);
    }

    private static string SanitizeSender(string sender) {
        return sender.Replace("\r", string.Empty).Replace("\n", string.Empty).Replace(" ", string.Empty);
    }
}
