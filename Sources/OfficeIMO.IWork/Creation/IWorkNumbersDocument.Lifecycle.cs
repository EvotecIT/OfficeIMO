namespace OfficeIMO.IWork;

public sealed partial class IWorkNumbersDocument : IDisposable {
    /// <summary>Gets the associated output path; stream saves do not change it.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    public static IWorkNumbersDocument Create(System.IO.Stream stream) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create();
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates a native authoring model associated with a path, without writing a file.</summary>
    public static IWorkNumbersDocument Create(string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var document = Create(); document.FilePath = Path.GetFullPath(path); return document;
    }

    /// <summary>Completes this managed authoring model's lifetime. No native application, file or caller stream is retained.</summary>
    public void Dispose() { }
}
