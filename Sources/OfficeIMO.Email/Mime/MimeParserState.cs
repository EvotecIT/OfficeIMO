namespace OfficeIMO.Email;

internal sealed class MimeParserState {
    // Every related container looks ahead into its root, so nested containers would otherwise classify the innermost entity
    // once per level. The source array tells the entities of separately decoded messages apart.
    private readonly Dictionary<(byte[] Data, int Offset, int Count), MimeParser.PreferredBodyKind> _lookaheadEntities = new();
    internal MimeParserState(EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, EmailProcessingBudget? budget = null) {
        Options = options;
        Diagnostics = diagnostics;
        CancellationToken = cancellationToken;
        Budget = budget ?? new EmailProcessingBudget(options);
        MessageCharset = ReadMessageCharset;
    }

    /// <summary>Finds the text charset of the current message, for raw 8-bit names in a part that declares none.</summary>
    internal Func<string?> MessageCharset { get; }

    /// <summary>The message whose parts are being parsed.</summary>
    internal MessageRange Message { get; set; }

    /// <summary>The bodies of the message whose parts are being parsed.</summary>
    internal MimeBodyAssembler Bodies { get; set; } = new MimeBodyAssembler();

    private string? ReadMessageCharset() {
        MessageRange message = Message;
        if (message.Data == null) return null;
        if (!message.CharsetRead) {
            Message = message = new MessageRange(message.Data, message.Offset, message.HeaderBytes, message.End,
                message.HasDoubledCarriageReturns, charsetRead: true,
                MimeHeaderParser.FindTextCharset(message.Data, message.Offset, message.HeaderBytes, message.End));
        }
        return message.Charset;
    }

    internal readonly struct MessageRange {
        internal MessageRange(byte[] data, int offset, int headerBytes, int end, bool hasDoubledCarriageReturns,
            bool charsetRead = false, string? charset = null) {
            Data = data;
            Offset = offset;
            HeaderBytes = headerBytes;
            End = end;
            HasDoubledCarriageReturns = hasDoubledCarriageReturns;
            CharsetRead = charsetRead;
            Charset = charset;
        }

        internal byte[]? Data { get; }
        internal int Offset { get; }
        internal int HeaderBytes { get; }
        internal int End { get; }
        /// <summary>True for a file that was saved in text mode twice, so each of its lines ends with CR CR LF.</summary>
        internal bool HasDoubledCarriageReturns { get; }
        internal bool CharsetRead { get; }
        internal string? Charset { get; }
    }

    internal EmailLoadOptions Options { get; }

    internal IList<EmailDiagnostic> Diagnostics { get; }

    internal CancellationToken CancellationToken { get; }

    internal EmailProcessingBudget Budget { get; }

    /// <summary>The MIME and message levels around the message being parsed.</summary>
    internal int EnclosingLevels { get; set; }

    internal void EnsureDepth(int mimeDepth) {
        if (mimeDepth > Options.MaxMimeDepth) throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxMimeDepth), mimeDepth, Options.MaxMimeDepth);
        if (EnclosingLevels + mimeDepth > Options.MaxTotalMimeLevels) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxMimeDepth), EnclosingLevels + mimeDepth, Options.MaxTotalMimeLevels);
        }
    }

    internal int PartCount { get; private set; }

    internal int AttachmentCount { get; private set; }

    internal long TotalAttachmentBytes { get; private set; }

    internal void CountPart() {
        ThrowIfCancellationRequested();
        Budget.CountPart();
        PartCount++;
    }

    internal void EnsurePendingPartCount(int pendingPartCount) {
        ThrowIfCancellationRequested();
        Budget.EnsurePendingParts(pendingPartCount);
    }

    /// <summary>Counts an entity that is looked at ahead of its turn, or returns true with the kind found the first time.</summary>
    internal bool TryGetLookahead(byte[] data, int bodyOffset, int bodyCount, out MimeParser.PreferredBodyKind kind) {
        ThrowIfCancellationRequested();
        if (_lookaheadEntities.TryGetValue((data, bodyOffset, bodyCount), out kind)) return true;
        if (_lookaheadEntities.Count >= Options.MaxParts) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxParts),
                _lookaheadEntities.Count + 1, Options.MaxParts);
        }
        // Reserved now, so the entities inside it count on top of it.
        _lookaheadEntities.Add((data, bodyOffset, bodyCount), MimeParser.PreferredBodyKind.None);
        return false;
    }

    internal void SetLookahead(byte[] data, int bodyOffset, int bodyCount, MimeParser.PreferredBodyKind kind) =>
        _lookaheadEntities[(data, bodyOffset, bodyCount)] = kind;

    internal void CountAttachment() {
        ThrowIfCancellationRequested();
        Budget.CountAttachmentOnly();
        AttachmentCount++;
    }

    internal void CountAttachmentBytes(long length) {
        Budget.CountAttachmentBytes(length);
        TotalAttachmentBytes = checked(TotalAttachmentBytes + length);
    }

    /// <summary>Whether a diagnostic added after the first <paramref name="start"/> matches.</summary>
    internal bool HasDiagnosticSince(int start, Func<EmailDiagnostic, bool> predicate) {
        for (int index = start; index < Diagnostics.Count; index++) {
            if (predicate(Diagnostics[index])) return true;
        }
        return false;
    }

    internal void ThrowIfCancellationRequested() {
        CancellationToken.ThrowIfCancellationRequested();
    }
}
