using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Reads selected archive content without filesystem publication or executing its contents.</summary>
public static partial class ArchiveReader {
    /// <summary>Reads a ZIP from bytes using the same strict member validation as extraction.
    /// Returns only after every selected payload is fully verified. Do not modify the input during this call.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or managed admission ceiling is exhausted.</exception>
    public static IReadOnlyList<ArchiveEntryData> ReadZip(byte[] bytes, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(bytes);
        var limits = (options ?? new ArchiveReadOptions()).Limits();
        ArchiveLimits.Check(bytes.LongLength, limits.Input, nameof(ArchiveReadOptions.MaxInputBytes));
        using var source = new MemoryStream(bytes, writable: false);
        return Read(source, limits, cancellationToken);
    }

    /// <summary>Reads from the stream's current position to EOF into a bounded snapshot.
    /// Supports nonseekable streams, leaves the caller's stream open, and advances its position by the bytes read.
    /// Selected content is independent of the stream after return.</summary>
    /// <exception cref="OfficeInspectionResourceLimitException">A configured or managed admission ceiling is exhausted.</exception>
    public static IReadOnlyList<ArchiveEntryData> ReadZip(Stream source, ArchiveReadOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead) throw new ArgumentException("A readable ZIP stream is required.", nameof(source));
        var limits = (options ?? new ArchiveReadOptions()).Limits();
        cancellationToken.ThrowIfCancellationRequested();
        using var snapshot = new MemoryStream();
        long inputMaximum = Math.Min(limits.Input, int.MaxValue);
        var buffer = new byte[81920];
        limits.Operation.AdmitInput(0);
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            long remaining = inputMaximum - snapshot.Length;
            int read = source.Read(buffer, 0, remaining >= buffer.Length ? buffer.Length : (int)remaining + 1);
            if (read == 0) break;
            if (read > remaining) throw ArchiveLimits.Exceeded(nameof(ArchiveReadOptions.MaxInputBytes), inputMaximum);
            limits.Operation.AdmitInput(read);
            snapshot.Write(buffer, 0, read);
        }
        return Read(snapshot, limits, cancellationToken, inputAdmitted: true);
    }

    private static IReadOnlyList<ArchiveEntryData> Read(Stream source, ArchiveLimits limits, CancellationToken token, bool inputAdmitted = false) {
        token.ThrowIfCancellationRequested();
        if (ArchiveExtractor.Detect(source, token) != ArchiveFormat.Zip) throw new NotSupportedException("A ZIP archive is required.");
        if (!inputAdmitted) limits.Operation.AdmitInput(source.Length);
        var files = new List<ArchiveEntryData>();
        ZipArchiveContent.Read(source, limits, (path, payload, record) => {
            long length = record.UncompressedSize;
            ArchiveLimits.Check(length, Math.Min(limits.Entry, int.MaxValue), nameof(ArchiveReadOptions.MaxEntryBytes));
            // Above the default entry ceiling, grow with bytes actually decoded from the member.
            byte[] content = length <= ArchiveReadOptions.DefaultMaxEntryBytes
                ? ZipArchiveContent.ReadDeclaredPayload(payload, (int)length, token)
                : OfficeStreamReader.ReadForwardBytes(payload, token, length);
            files.Add(new ArchiveEntryData(path, content));
        }, token);
        token.ThrowIfCancellationRequested();
        return Array.AsReadOnly(files.OrderBy(file => file.RelativePath, StringComparer.Ordinal).ToArray());
    }
}
