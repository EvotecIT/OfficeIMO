using OfficeIMO.Core.Internal;

namespace OfficeIMO.Invoicing;

/// <summary>Limits for reading invoice XML with <see cref="InvoiceParser"/> or <see cref="InvoiceSourceDocument"/>.</summary>
/// <remarks>
/// Reading always rejects DTDs and external entities, and caps the XML at 100,000 nodes, 200,000 attributes and depth 128.
/// Those ceilings are fixed; only the input size can be lowered.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class InvoiceLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>The largest invoice XML the readers accept: 16 MiB.</summary>
    private const string LimitOwner = "invoice";
    internal const long MaxInputBytesCeiling = OfficeIMO.Internal.Invoicing.InvoiceProfileDeclaration.MaxXmlBytes;

    /// <summary>Maximum encoded input size, including a byte order mark. Defaults to 16 MiB, which is also the largest accepted value.</summary>
    public long MaxInputBytes { get; set; } = MaxInputBytesCeiling;

    /// <summary>Creates an independent copy.</summary>
    public InvoiceLoadOptions Clone() => (InvoiceLoadOptions)MemberwiseClone();

    internal static InvoiceLoadOptions Snapshot(InvoiceLoadOptions? options) {
        InvoiceLoadOptions copy = options?.Clone() ?? new InvoiceLoadOptions();
        if (copy.MaxInputBytes < 1 || copy.MaxInputBytes > MaxInputBytesCeiling)
            throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), copy.MaxInputBytes, "The invoice input limit must be between 1 byte and 16 MiB.");
        return copy;
    }

    /// <summary>Copies the bytes after checking the size limit.</summary>
    internal byte[] Capture(ReadOnlyMemory<byte> bytes) {
        ValidateLength(bytes.Length);
        return bytes.ToArray();
    }

    private void ValidateLength(int length) {
        if (length > MaxInputBytes) throw TooLarge();
        if (length == 0) throw new InvalidDataException("Invoice XML is empty.");
    }

    private OfficeLimitExceededException TooLarge() => new(LimitOwner, nameof(MaxInputBytes), MaxInputBytes,
        message: "Invoice XML exceeds the maximum of " + MaxInputBytes + " bytes.");

    /// <summary>Reads the rest of a stream from its current position, consuming at most the limit plus one byte. The stream stays open.</summary>
    internal byte[] Capture(Stream stream, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("Invoice XML stream must be readable.", nameof(stream));
        using var buffer = new MemoryStream();
        byte[] chunk = new byte[8192];
        while (true) {
            cancellationToken.ThrowIfCancellationRequested();
            int count = stream.Read(chunk, 0, (int)Math.Min(chunk.Length, MaxInputBytes + 1L - buffer.Length));
            if (count == 0) break;
            buffer.Write(chunk, 0, count);
            if (buffer.Length > MaxInputBytes) throw TooLarge();
        }
        ValidateLength((int)buffer.Length);
        return buffer.ToArray();
    }

    /// <summary>Reads the remaining invoice XML asynchronously without taking ownership of the stream.</summary>
    internal async Task<byte[]> CaptureAsync(Stream stream, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = await OfficeInvalidFile.ReadLimitedAsync(LimitOwner,
            () => OfficeStreamReader.ReadRemainingBytesAsync(stream, cancellationToken, MaxInputBytes)).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        ValidateLength(bytes.Length);
        return bytes;
    }

    /// <summary>Reads a file, checking its length before buffering.</summary>
    internal byte[] Capture(string path, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(Path.GetFullPath(path), FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
        if (stream.Length > MaxInputBytes) throw TooLarge();
        return Capture(stream, cancellationToken);
    }
}
