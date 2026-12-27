namespace OfficeIMO.Email.Store;

/// <summary>Pins a selected-read source to its indexed bytes and invalidates retained content on change.</summary>
internal sealed class EmailStoreSourceGuard {
    /// <summary>
    /// Age from which a write time tells of every later write. File systems store times in steps of up to two seconds, so a
    /// file that was written just now can change again and keep its time.
    /// </summary>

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
    /// Compares the complete source for each independent read. Bulk reads compare it at both boundaries
    /// and check the length and available write time between items.
    /// </summary>
    /// <param name="source">Open source.</param>
    /// <param name="cancellationToken">Cancels the comparison.</param>
    internal void Validate(Stream source, CancellationToken cancellationToken) => Validate(source, complete: false, cancellationToken);

    /// <summary>Compares the complete source with its indexed bytes.</summary>
    internal void ValidateComplete(Stream source, CancellationToken cancellationToken) => Validate(source, complete: true, cancellationToken);

    private void Validate(Stream source, bool complete, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_changed) throw ChangedSource();
        try {
            if (source.Length != _length) throw ChangedSource();
            if (_fingerprint == null) return;
            DateTime? writeTime = GetWriteTime(source);
            if (!complete && _bulkReads > 0 && writeTime == _verifiedWriteTime) return;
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
            try { ValidateComplete(source, cancellationToken); }
            finally { if (ownsStream) source.Dispose(); }
        }
        _bulkReads++;
        return new BulkReadScope(this, open, ownsStream, cancellationToken);
    }

    private void VerifyFingerprint(Stream source, CancellationToken cancellationToken) {
        if (!string.Equals(_fingerprint, EmailStoreSourceFingerprint.Compute(source, _length, _maximumBytes, cancellationToken),
            StringComparison.Ordinal)) throw ChangedSource();
    }

    /// <summary>Last write time of the open file, or null when it is unknown or the source is not a file.</summary>
    internal static DateTime? GetWriteTime(Stream source) {
        if (source is not FileStream file) return null;
#if NET7_0_OR_GREATER
        DateTime writeTime = File.GetLastWriteTimeUtc(file.SafeFileHandle);
#else
        // The path of a link gives the time of the link, which stays when the file behind it is written.
        var entry = new FileInfo(file.Name);
        if (!entry.Exists || (entry.Attributes & FileAttributes.ReparsePoint) != 0) return null;
        DateTime writeTime = entry.LastWriteTimeUtc;
#endif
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
            try { _guard.ValidateComplete(source, _cancellationToken); }
            finally { if (_ownsStream) source.Dispose(); }
        }
    }

    private void Invalidate() { _changed = true; _invalidate(); }
    private static InvalidDataException ChangedSource() =>
        new InvalidDataException("The email-store source changed after indexing; reopen the session.");
}
