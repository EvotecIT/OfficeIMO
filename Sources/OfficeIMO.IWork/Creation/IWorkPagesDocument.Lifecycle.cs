namespace OfficeIMO.IWork;

public sealed partial class IWorkPagesDocument : IDisposable {
    /// <summary>Gets the associated output path; stream saves do not change it.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates a native authoring model associated with a path, without writing a file.</summary>
    public static IWorkPagesDocument Create(string path, IWorkPagesCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var document = Create(options); document.FilePath = Path.GetFullPath(path); return document;
    }

    /// <summary>Completes this managed authoring model's lifetime. No native application, file or caller stream is retained.</summary>
    public void Dispose() { }
}
