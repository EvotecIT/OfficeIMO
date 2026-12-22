namespace OfficeIMO.Email;

internal sealed class MimeParserState {
    private readonly HashSet<(int Offset, int Count)> _lookaheadEntities = new();
    internal MimeParserState(EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, EmailProcessingBudget? budget = null) {
        Options = options;
        Diagnostics = diagnostics;
        CancellationToken = cancellationToken;
        Budget = budget ?? new EmailProcessingBudget(options);
    }

    internal EmailLoadOptions Options { get; }

    internal IList<EmailDiagnostic> Diagnostics { get; }

    internal CancellationToken CancellationToken { get; }

    internal EmailProcessingBudget Budget { get; }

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

    internal void CountLookaheadEntity(int bodyOffset, int bodyCount) {
        ThrowIfCancellationRequested();
        if (!_lookaheadEntities.Add((bodyOffset, bodyCount))) return;
        if (_lookaheadEntities.Count > Options.MaxPartCount) {
            throw EmailLimit.Exceeded(nameof(EmailLoadOptions.MaxPartCount),
                _lookaheadEntities.Count, Options.MaxPartCount);
        }
    }

    internal void CountAttachment() {
        ThrowIfCancellationRequested();
        Budget.CountAttachmentOnly();
        AttachmentCount++;
    }

    internal void CountAttachmentBytes(long length) {
        Budget.CountAttachmentBytes(length);
        TotalAttachmentBytes = checked(TotalAttachmentBytes + length);
    }

    internal void EnsureAttachmentWithinLimits(long length) {
        ThrowIfCancellationRequested();
        Budget.EnsureAttachmentBytes(length);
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
