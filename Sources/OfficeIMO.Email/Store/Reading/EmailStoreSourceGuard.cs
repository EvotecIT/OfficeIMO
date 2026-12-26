namespace OfficeIMO.Email.Store;

/// <summary>Pins a selected-read source to its indexed bytes and invalidates retained content on change.</summary>
internal sealed class EmailStoreSourceGuard {
    private readonly long _length;
    private readonly long _maximumBytes;
    private readonly string? _fingerprint;
    private readonly Action _invalidate;
    private int _bulkReads;
    private DateTime? _verifiedWriteTime;
    private bool _changed;

    internal EmailStoreSourceGuard(Stream source, long length, long maximumBytes, Action invalidate,
        CancellationToken cancellationToken, bool isSnapshot = false) {
        _length = length;
        _maximumBytes = maximumBytes;
        _invalidate = invalidate;
        DateTime? writeTime = GetWriteTime(source);
        try {
            _fingerprint = isSnapshot ? null : EmailStoreSourceFingerprint.Compute(source, length, maximumBytes, cancellationToken);
        } catch (InvalidDataException) { Invalidate(); throw; }
        _verifiedWriteTime = writeTime;
    }

    /// <summary>
    /// Compares the source with its indexed bytes. During a bulk read, which compares them when it starts and ends, one read
    /// checks only the length and the file time, so reading every item does not read the whole source again for each one.
    /// </summary>
    /// <param name="source">Open source.</param>
    /// <param name="cancellationToken">Cancels the comparison.</param>
    /// <param name="trustWriteTime">
    /// Whether an unchanged length and file time are enough outside a bulk read too. A source without a file time is always
    /// compared in full.
    /// </param>
    internal void Validate(Stream source, CancellationToken cancellationToken, bool trustWriteTime = false) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_changed) throw ChangedSource();
        try {
            if (source.Length != _length) throw ChangedSource();
            if (_fingerprint == null) return;
            DateTime? writeTime = GetWriteTime(source);
            if ((_bulkReads > 0 || trustWriteTime && writeTime.HasValue) && writeTime == _verifiedWriteTime) return;
            VerifyFingerprint(source, cancellationToken);
            _verifiedWriteTime = writeTime;
        } catch (InvalidDataException) { Invalidate(); throw; }
    }

    /// <summary>
    /// Starts a scope that reads many items and compares the complete source once at each end. Scopes can nest; only the
    /// outer one compares.
    /// </summary>
    /// <param name="open">Opens the source, or returns the stream the session keeps open.</param>
    /// <param name="ownsStream">Whether each opened stream is disposed after its use.</param>
    /// <param name="cancellationToken">Cancels the comparisons.</param>
    internal IDisposable BeginBulkRead(Func<Stream> open, bool ownsStream, CancellationToken cancellationToken) {
        if (_bulkReads == 0) {
            Stream source = open();
            try {
                DateTime? writeTime = GetWriteTime(source);
                Validate(source, cancellationToken);
                _verifiedWriteTime = writeTime;
            } finally { if (ownsStream) source.Dispose(); }
        }
        _bulkReads++;
        return new BulkReadScope(this, open, ownsStream, cancellationToken);
    }

    private void VerifyFingerprint(Stream source, CancellationToken cancellationToken) {
        if (!string.Equals(_fingerprint, EmailStoreSourceFingerprint.Compute(source, _length, _maximumBytes, cancellationToken),
            StringComparison.Ordinal)) throw ChangedSource();
    }

    internal static DateTime? GetWriteTime(Stream source) {
        if (source is not FileStream file) return null;
        DateTime writeTime = File.GetLastWriteTimeUtc(file.Name);
        // The time of a file that is no longer there, for example after it was renamed.
        return writeTime.Year <= 1601 ? null : writeTime;
    }

    private sealed class BulkReadScope : IDisposable {
        private readonly EmailStoreSourceGuard _guard;
        private readonly Func<Stream> _open;
        private readonly bool _ownsStream;
        private readonly CancellationToken _cancellationToken;
        private bool _disposed;

        internal BulkReadScope(EmailStoreSourceGuard guard, Func<Stream> open, bool ownsStream, CancellationToken cancellationToken) {
            _guard = guard;
            _open = open;
            _ownsStream = ownsStream;
            _cancellationToken = cancellationToken;
        }

        public void Dispose() {
            if (_disposed) return;
            _disposed = true;
            if (--_guard._bulkReads > 0) return;
            Stream source = _open();
            try { _guard.Validate(source, _cancellationToken); }
            finally { if (_ownsStream) source.Dispose(); }
        }
    }

    private void Invalidate() { _changed = true; _invalidate(); }
    private static InvalidDataException ChangedSource() =>
        new InvalidDataException("The email-store source changed after indexing; reopen the session.");
}
