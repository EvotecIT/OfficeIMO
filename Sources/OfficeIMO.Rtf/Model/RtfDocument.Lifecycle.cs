namespace OfficeIMO.Rtf;

public sealed partial class RtfDocument : IDisposable {
    /// <summary>Gets the associated destination set by path creation, loading or a successful file save.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates an empty document associated with a path, without writing it.</summary>
    public static RtfDocument Create(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RtfDocument document = Create();
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Saves to the associated path. In-memory documents must first supply a file destination.</summary>
    public void Save(RtfSaveOptions? options = null) {
        Save(GetAssociatedPath(), options);
    }

    /// <summary>Asynchronously saves to the associated path without changing caller-owned streams.</summary>
    public Task SaveAsync(RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        return SaveAsync(GetAssociatedPath(), options, cancellationToken);
    }

    /// <summary>Releases the document without saving. The in-memory model owns no external resources.</summary>
    public void Dispose() {
    }

    private string GetAssociatedPath() => FilePath ?? throw new InvalidOperationException("The document has no associated path. Supply a destination to Save.");
}
