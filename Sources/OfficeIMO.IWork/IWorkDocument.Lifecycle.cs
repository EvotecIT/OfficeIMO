namespace OfficeIMO.IWork;

public sealed partial class IWorkDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.IWork;

    /// <summary>Gets the captured source file path; directory bundles and byte/stream loads have no file association.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Completes this captured snapshot's lifetime. Captured data and views do not own input streams.</summary>
    public void Dispose() { }

    internal CancellationToken GetConversionCancellation(CancellationToken operationToken) =>
        operationToken.CanBeCanceled ? operationToken : _cancellationToken;
}

public sealed partial class IWorkNativeEditSession : IDisposable {
    private string? _filePath;
    /// <summary>Gets the last successful output path, falling back to the captured source file.</summary>
    public string? FilePath { get => _filePath ?? Source.FilePath; private set => _filePath = value; }

    /// <summary>Completes the managed editing lifetime without disposing its independently owned source snapshot.</summary>
    public void Dispose() { }
}
