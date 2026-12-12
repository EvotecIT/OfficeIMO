namespace OfficeIMO.Pdf;

/// <summary>Per-page managed render result.</summary>
public sealed class PdfPageRenderResult {
    private readonly byte[]? _bytes;

    // The bytes come from the page encoder and are kept without a copy. Bytes returns a copy to callers.
    internal PdfPageRenderResult(
        int pageNumber,
        global::OfficeIMO.Drawing.OfficeImageExportFormat format,
        byte[]? bytes,
        int width,
        int height,
        TimeSpan elapsed,
        IReadOnlyList<PdfRenderCapabilityDiagnostic> capabilityDiagnostics,
        int maximumDiagnosticCharacters,
        IReadOnlyList<string>? messages = null) {
        PageNumber = pageNumber;
        Format = format;
        _bytes = bytes;
        Width = width;
        Height = height;
        Elapsed = elapsed;
        CapabilityDiagnostics = capabilityDiagnostics.ToArray();
        var diagnostics = new List<string>(capabilityDiagnostics.Count + (messages?.Count ?? 0));
        int remainingCharacters = maximumDiagnosticCharacters;
        if (messages != null) foreach (string message in messages) AddDiagnostic(message);
        for (int i = 0; i < capabilityDiagnostics.Count; i++)
            AddDiagnostic(capabilityDiagnostics[i].Code + ": " + capabilityDiagnostics[i].Message);
        Diagnostics = diagnostics.Count == 0 ? Array.Empty<string>() : diagnostics.AsReadOnly();

        void AddDiagnostic(string value) {
            if (remainingCharacters <= 0) return;
            if (value.Length > remainingCharacters) value = value.Substring(0, remainingCharacters);
            diagnostics.Add(value);
            remainingCharacters -= value.Length;
        }
    }

    /// <summary>One-based source page number.</summary>
    public int PageNumber { get; }
    /// <summary>Requested output format.</summary>
    public global::OfficeIMO.Drawing.OfficeImageExportFormat Format { get; }
    /// <summary>Rendered bytes, or null when the page failed.</summary>
    public byte[]? Bytes => _bytes == null ? null : (byte[])_bytes.Clone();
    /// <summary>Output width in pixels.</summary>
    public int Width { get; }
    /// <summary>Output height in pixels.</summary>
    public int Height { get; }
    /// <summary>Elapsed render time.</summary>
    public TimeSpan Elapsed { get; }
    /// <summary>Stable per-page diagnostics.</summary>
    public IReadOnlyList<string> Diagnostics { get; }
    /// <summary>Typed skipped or simplified operator/resource diagnostics backed by the generated capability manifest.</summary>
    public IReadOnlyList<PdfRenderCapabilityDiagnostic> CapabilityDiagnostics { get; }
    /// <summary>True when output bytes were produced.</summary>
    public bool Succeeded => _bytes is not null;
    internal long OutputByteLength => _bytes?.LongLength ?? 0L;
}
