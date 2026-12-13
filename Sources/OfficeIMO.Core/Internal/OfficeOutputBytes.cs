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
            loss = new OfficeDiagnostic(OfficeDiagnosticCodes.ContentOmitted, OfficeDiagnosticSeverity.Warning,
                "The " + encoding.WebName + " encoding cannot represent every character of the document.", "Encoding", format, OfficeConversionLossKind.Omission);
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

    internal static void ToStream(Stream destination, byte[] bytes, OfficeOutputOptions options) {
        ArgumentNullException.ThrowIfNull(destination);
        OfficeStreamWriter.WriteAllBytes(destination, Check(bytes, options));
    }

    internal static Task ToStreamAsync(Stream destination, byte[] bytes, OfficeOutputOptions options, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(destination);
        return OfficeStreamWriter.WriteAllBytesAsync(destination, Check(bytes, options), cancellationToken);
    }
}
