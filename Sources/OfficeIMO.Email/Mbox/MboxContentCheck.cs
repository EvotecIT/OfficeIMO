using OfficeIMO.Core.Internal;
namespace OfficeIMO.Email;

/// <summary>What a mailbox does to the attachments of a message.</summary>
internal enum MboxContentChange {
    /// <summary>Every attachment comes back byte for byte.</summary>
    None = 0,
    /// <summary>Only the line ends of an attachment that is declared as text lines change from CRLF to LF.</summary>
    LineEnds = 1,
    /// <summary>The content of an attachment changes, or the message is nested too deeply to tell.</summary>
    Content = 2
}

/// <summary>Finds attachments that an mbox file cannot give back byte for byte.</summary>
/// <remarks>
/// An mbox file ends every line with LF and has to escape lines that look like a separator. Base64 is not affected. Content
/// that is stored without an encoding, or as quoted-printable with its own line breaks, is.
/// </remarks>
internal static class MboxContentCheck {
    // The parser is recursive, and the message can hold content that was never parsed. A 1 MB stack takes about 190 levels in
    // a debug build and 250 in a release build.
    private const int MaxLevels = 128;
    private const int MaxCount = 100_000;

    /// <summary>Compares the attachments of a message with what a reader gets back from the mailbox.</summary>
    /// <param name="document">The message that was written. It decides whether the bytes have to be parsed at all.</param>
    /// <param name="message">The message before it goes into the mailbox.</param>
    /// <param name="isOriginal">Whether the bytes are the received ones. A message that was written again uses base64 except for retained parts.</param>
    /// <param name="restore">Returns the bytes that a reader gets back.</param>
    internal static MboxContentChange Find(EmailDocument document, byte[] message, bool isOriginal, Func<byte[]> restore) {
        bool endsLine = message.Length == 0 || message[message.Length - 1] == '\n';
        if (!MayChange(document, isOriginal, endsLine)) return MboxContentChange.None;
        byte[] restored = restore();
        if (message.AsSpan().SequenceEqual(restored)) return MboxContentChange.None;
        try {
            using EmailReadResult before = Read(message), after = Read(restored);
            // An attached message that was not parsed can hold any content.
            if (before.Diagnostics.Any(static diagnostic => diagnostic.Code == MimeParser.NestedMessageLimitDiagnosticCode)) return MboxContentChange.Content;
            return Compare(before.Document, after.Document);
        } catch (OfficeLimitExceededException) {
            return MboxContentChange.Content;
        }
    }

    private static bool MayChange(EmailDocument root, bool isOriginal, bool endsLine) {
        foreach (EmailAttachment attachment in Attachments(root, includeRetainedOnly: !isOriginal)) {
            if (attachment.EmbeddedDocument != null) continue;
            // A rebuilt message holds an attached one without an encoding, whatever it had before.
            if (MimeTextCodec.NormalizeTransferEncoding(attachment.MimeTransferEncoding) == "base64" &&
                (isOriginal || attachment.ContentType?.StartsWith("message/", StringComparison.OrdinalIgnoreCase) != true)) continue;
            if (!endsLine || attachment.Content == null || Array.IndexOf(attachment.Content, (byte)'\r') >= 0) return true;
        }
        return false;
    }

    private static MboxContentChange Compare(EmailDocument before, EmailDocument after) {
        EmailAttachment[] first = Attachments(before).ToArray(), second = Attachments(after).ToArray();
        if (first.Length != second.Length) return MboxContentChange.Content;
        var found = MboxContentChange.None;
        for (int index = 0; index < first.Length; index++) {
            EmailAttachment attachment = first[index];
            // The attachments of an attached message follow in the list. The message itself consists of lines.
            if (attachment.EmbeddedDocument != null && second[index].EmbeddedDocument != null) continue;
            byte[] content = attachment.Content ?? Array.Empty<byte>(), stored = second[index].Content ?? Array.Empty<byte>();
            if (content.AsSpan().SequenceEqual(stored)) continue;
            bool sameLines = NormalizeLineEndings(content).AsSpan().SequenceEqual(NormalizeLineEndings(stored));
            if (sameLines && ConsistsOfLines(attachment)) continue;
            if (!sameLines || MimeTextCodec.NormalizeTransferEncoding(attachment.MimeTransferEncoding) == "binary") return MboxContentChange.Content;
            found = MboxContentChange.LineEnds;
        }
        return found;
    }

    // Delivery reports, further body texts and PGP signatures are lines of mail, whatever ends them.
    private static bool ConsistsOfLines(EmailAttachment attachment) => attachment.IsDetachedSignature ||
        attachment.ContentType is { } type && (type.StartsWith("message/", StringComparison.OrdinalIgnoreCase) ||
            attachment.IsMimeBodyPart && type.StartsWith("text/", StringComparison.OrdinalIgnoreCase));

    /// <summary>Lists the attachments of the message and of the messages in it, each message once.</summary>
    private static IEnumerable<EmailAttachment> Attachments(EmailDocument root, bool includeRetainedOnly = false) {
        var visited = new HashSet<EmailDocument> { root };
        var pending = new Stack<(EmailDocument Document, bool IsRetained)>();
        pending.Push((root, !includeRetainedOnly));
        while (pending.Count > 0) {
            (EmailDocument document, bool isRetained) = pending.Pop();
            foreach (EmailAttachment attachment in document.AttachmentList) {
                bool keepsBytes = isRetained || MimeWriter.CanPreservePartHeaders(attachment) || attachment.HasUndecodedContent ||
                    attachment.EmbeddedDocument != null && attachment.Content != null ||
                    // An attached message that was not parsed is written as it was read.
                    attachment.EmbeddedDocument == null && attachment.ContentType?.StartsWith("message/", StringComparison.OrdinalIgnoreCase) == true ||
                    attachment.ContentType?.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase) == true;
                if (keepsBytes) yield return attachment;
                if (attachment.EmbeddedDocument is { } embedded && visited.Add(embedded)) pending.Push((embedded, keepsBytes));
            }
        }
    }

    // The message was read before, maybe with higher limits than the defaults. Its size is known, so only counts and levels are limited.
    private static EmailReadResult Read(byte[] message) => new EmailDocumentReader(new EmailLoadOptions {
        MaxInputBytes = long.MaxValue, MaxHeaderBytes = int.MaxValue, MaxHeaders = MaxCount, MaxParts = MaxCount,
        MaxAttachmentBytes = long.MaxValue, MaxTotalAttachmentBytes = long.MaxValue, MaxDecodedPropertyBytes = long.MaxValue,
        MaxAttachments = MaxCount, MaxMimeDepth = MaxLevels, MaxNestedMessageDepth = MaxLevels, MaxTotalMimeLevels = MaxLevels
    }).ReadDocument(new MemoryStream(message, writable: false), EmailReadContentStorage.Memory, "message.eml", CancellationToken.None);

    /// <summary>Ends every line with LF, as an mbox file does.</summary>
    internal static byte[] NormalizeLineEndings(byte[] input) {
        if (Array.IndexOf(input, (byte)'\r') < 0) return input;
        using var output = new MemoryStream(input.Length);
        for (int index = 0; index < input.Length; index++) {
            if (input[index] == '\r') {
                if (index + 1 < input.Length && input[index + 1] == '\n') index++;
                output.WriteByte((byte)'\n');
            } else {
                output.WriteByte(input[index]);
            }
        }
        return output.ToArray();
    }
}
