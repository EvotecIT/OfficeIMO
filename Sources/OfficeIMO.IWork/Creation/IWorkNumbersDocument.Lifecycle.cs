namespace OfficeIMO.IWork;

public sealed partial class IWorkNumbersDocument : IDisposable {
    /// <summary>Gets the associated output path; stream saves do not change it.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static IWorkNumbersDocument Create(System.IO.Stream stream, IWorkNumbersCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates a native authoring model associated with a path, without writing a file.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static IWorkNumbersDocument Create(string path, IWorkNumbersCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        var document = Create(options); document.FilePath = Path.GetFullPath(path); return document;
    }

    /// <summary>Completes this managed authoring model's lifetime. No native application, file or caller stream is retained.</summary>
    public void Dispose() { }
}
