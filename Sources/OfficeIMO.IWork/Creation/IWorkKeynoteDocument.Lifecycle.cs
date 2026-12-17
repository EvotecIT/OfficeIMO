namespace OfficeIMO.IWork;

public sealed partial class IWorkKeynoteDocument : IDisposable {
    /// <summary>Gets the associated output path; stream saves do not change it.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    public static IWorkKeynoteDocument Create(System.IO.Stream stream, IWorkKeynoteCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates a native authoring model associated with a path, without writing a file.</summary>
    public static IWorkKeynoteDocument Create(string path, IWorkKeynoteCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var document = Create(options); document.FilePath = Path.GetFullPath(path); return document;
    }

    /// <summary>Completes this managed authoring model's lifetime. No native application, file or caller stream is retained.</summary>
    public void Dispose() { }
}
