namespace OfficeIMO.Core.Internal;

/// <summary>
/// Writes a completed in-memory output within the call's <see cref="OfficeOutputOptions.MaxOutputBytes"/> and, for path saves,
/// its <see cref="OfficeOutputOptions.FileConflict"/>. Stream saves replace the contents of a seekable stream and rewind it.
/// </summary>
internal static class OfficeOutputBytes {
    /// <summary>Throws when <paramref name="bytes"/> is larger than the output limit; otherwise returns it.</summary>
    internal static byte[] Check(byte[] bytes, OfficeOutputOptions options) {
        ArgumentNullException.ThrowIfNull(bytes);
        ArgumentNullException.ThrowIfNull(options);
        OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.Length, options);
        return bytes;
    }

    /// <summary>
    /// Throws when <paramref name="text"/> would encode to more than the output limit; otherwise returns it. Text methods use this,
    /// so a limit means the same there as for the bytes a save writes. <paramref name="encoding"/> defaults to UTF-8.
    /// </summary>
    internal static string Check(string text, System.Text.Encoding? encoding, OfficeOutputOptions options) {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(options);
        encoding ??= System.Text.Encoding.UTF8;
        // A character takes at most eight bytes, shift sequences included, so ordinary text is not measured. A fallback may
        // write several characters for one, and then the text is always measured.
        if (encoding.EncoderFallback.MaxCharCount <= 1 && text.Length <= options.MaxOutputBytes / 8) return text;
        if (encoding.EncoderFallback is System.Text.EncoderExceptionFallback) {
            // Returning text encodes nothing, so a character the encoding refuses is counted as its replacement.
            encoding = (System.Text.Encoding)encoding.Clone();
            encoding.EncoderFallback = System.Text.EncoderFallback.ReplacementFallback;
        }
        OfficeBoundedDocumentSave.EnsureWithinLimit(encoding.GetByteCount(text), options);
        return text;
    }

    /// <summary>
    /// Encodes <paramref name="text"/>. Under <see cref="OfficeLossPolicy.Fail"/> a character the encoding cannot represent
    /// throws instead of becoming a replacement character.
    /// </summary>
    internal static byte[] Encode(string text, System.Text.Encoding encoding, OfficeOutputOptions options, string format) =>
        Encode(text, encoding, options, format, out _);

    /// <summary>
    /// Encodes <paramref name="text"/> and returns the finding for characters the encoding replaced, or null when it wrote them all.
    /// </summary>
    internal static byte[] Encode(string text, System.Text.Encoding encoding, OfficeOutputOptions options, string format, out OfficeDiagnostic? loss) {
        loss = null;
        var strict = (System.Text.Encoding)encoding.Clone();
        strict.EncoderFallback = System.Text.EncoderFallback.ExceptionFallback;
        try {
            return strict.GetBytes(text);
        } catch (System.Text.EncoderFallbackException) {
            loss = EncodingLoss(encoding, format);
            if (options.LossPolicy == OfficeLossPolicy.Fail)
                new OfficeConversionReport(format, format, diagnostics: new List<OfficeDiagnostic> { loss }).ThrowIfLoss();
            return encoding.GetBytes(text);
        }
    }

    /// <summary>Commits <paramref name="bytes"/> to <paramref name="path"/>. With <paramref name="requireAtomicReplacement"/> an
    /// existing destination is never moved aside; a file system without atomic replacement fails the save instead.</summary>
    internal static void ToPath(string path, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default,
        bool requireAtomicReplacement = false) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        Check(bytes, options);
        cancellationToken.ThrowIfCancellationRequested();
        if (requireAtomicReplacement) OfficeFileCommit.WriteAtomically(path, stream => stream.Write(bytes, 0, bytes.Length), cancellationToken, policy);
        else OfficeFileCommit.Write(path, stream => stream.Write(bytes, 0, bytes.Length), cancellationToken, policy);
    }

    internal static Task ToPathAsync(string path, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default,
        bool requireAtomicReplacement = false) {
        ArgumentNullException.ThrowIfNull(path);
        OfficeFileCommit.ConflictPolicy policy = OfficeFileCommit.ForSave(options.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        Check(bytes, options);
        cancellationToken.ThrowIfCancellationRequested();
        return requireAtomicReplacement
            ? OfficeFileCommit.WriteAtomicallyAsync(path, (stream, token) => stream.WriteAsync(bytes, 0, bytes.Length, token), cancellationToken, policy)
            : OfficeFileCommit.WriteAllBytesAsync(path, bytes, policy, cancellationToken);
    }

    /// <summary>
    /// Writes <paramref name="bytes"/> to a stream. The old content of a seekable stream is gone once it is truncated, so that write
    /// always finishes. A stream that can't seek, such as a network response, stops after the write during which the token is canceled.
    /// </summary>
    internal static void ToStream(Stream destination, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(destination);
        Check(bytes, options);
        cancellationToken.ThrowIfCancellationRequested();
        if (destination.CanSeek) OfficeStreamWriter.WriteAllBytes(destination, bytes);
        else OfficeStreamWriter.WriteAllBytesWithCancellation(destination, bytes, cancellationToken);
    }

    /// <inheritdoc cref="ToStream"/>
    internal static Task ToStreamAsync(Stream destination, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        return OfficeStreamWriter.WriteAllBytesAsync(destination, Check(bytes, options), cancellationToken);
    }

    /// <summary>Encodes text and adds a character the encoding can't represent to the report of the save.</summary>
    internal static byte[] Encode(string text, System.Text.Encoding encoding, OfficeOutputOptions options, string format, OfficeSaveReport saved) {
        byte[] bytes = Encode(text, encoding, options, format, out OfficeDiagnostic? loss);
        if (loss != null) saved.Add(loss);
        return bytes;
    }

    internal static OfficeDiagnostic EncodingLoss(System.Text.Encoding encoding, string format) =>
        new(OfficeDiagnosticCodes.ContentOmitted, OfficeDiagnosticSeverity.Warning,
            "The " + encoding.WebName + " encoding cannot represent every character of the document.", "Encoding", format, OfficeConversionLossKind.Omission);

    /// <summary>Encodes a document, publishes it at a path and returns the report of the save.</summary>
    internal static OfficeConversionReport SaveToPath(string format, string path, OfficeOutputOptions options, int itemsWritten,
        Func<OfficeSaveReport, byte[]> encode, CancellationToken cancellationToken, bool requireAtomicReplacement = false) {
        OfficeSaveReport saved = Begin(format, path, cancellationToken);
        byte[] bytes = encode(saved);
        ToPath(path, bytes, options, cancellationToken, requireAtomicReplacement);
        ReportCompleted(options, itemsWritten, bytes, path);
        return saved.ToPath(path, itemsWritten);
    }

    /// <inheritdoc cref="SaveToPath"/>
    internal static async Task<OfficeConversionReport> SaveToPathAsync(string format, string path, OfficeOutputOptions options, int itemsWritten,
        Func<OfficeSaveReport, byte[]> encode, CancellationToken cancellationToken, bool requireAtomicReplacement = false) {
        OfficeSaveReport saved = Begin(format, path, cancellationToken);
        byte[] bytes = encode(saved);
        await ToPathAsync(path, bytes, options, cancellationToken, requireAtomicReplacement).ConfigureAwait(false);
        ReportCompleted(options, itemsWritten, bytes, path);
        return saved.ToPath(path, itemsWritten);
    }

    /// <summary>Encodes a document, writes it to a stream and returns the report of the save.</summary>
    internal static OfficeConversionReport SaveToStream(string format, Stream stream, OfficeOutputOptions options, int itemsWritten,
        Func<OfficeSaveReport, byte[]> encode, CancellationToken cancellationToken) {
        OfficeSaveReport saved = Begin(format, stream, cancellationToken);
        byte[] bytes = encode(saved);
        ToStream(stream, bytes, options, cancellationToken);
        ReportCompleted(options, itemsWritten, bytes);
        return saved.ToStream(format, itemsWritten);
    }

    /// <inheritdoc cref="SaveToStream"/>
    internal static async Task<OfficeConversionReport> SaveToStreamAsync(string format, Stream stream, OfficeOutputOptions options, int itemsWritten,
        Func<OfficeSaveReport, byte[]> encode, CancellationToken cancellationToken) {
        OfficeSaveReport saved = Begin(format, stream, cancellationToken);
        byte[] bytes = encode(saved);
        await ToStreamAsync(stream, bytes, options, cancellationToken).ConfigureAwait(false);
        ReportCompleted(options, itemsWritten, bytes);
        return saved.ToStream(format, itemsWritten);
    }

    private static void ReportCompleted(OfficeOutputOptions options, int items, byte[] bytes, string? path = null) =>
        options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, items, items,
            destinationPath: path == null ? null : Path.GetFullPath(path), completedBytes: bytes.LongLength));

    private static OfficeSaveReport Begin(string format, string path, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        return new OfficeSaveReport(format);
    }

    private static OfficeSaveReport Begin(string format, Stream stream, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        return new OfficeSaveReport(format);
    }
}
