using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

public sealed partial class OneNoteNotebook {
    private System.IO.Stream? _destinationStream;

    private const string PackageFormat = "ONEPKG";

    /// <summary>Gets the <c>.onepkg</c> file the notebook was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates an empty notebook in memory.</summary>
    public static OneNoteNotebook Create(OneNoteCreateOptions? options = null) => new OneNoteNotebook { Name = options?.Name ?? string.Empty };

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static OneNoteNotebook Create(System.IO.Stream stream, OneNoteCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty notebook associated with a <c>.onepkg</c> path without writing it. Its name is the file name unless the options set one.</summary>
    /// <param name="path">The package <see cref="Save(OneNoteSaveOptions?, CancellationToken)"/> writes to.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static OneNoteNotebook Create(string path, OneNoteCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        return new OneNoteNotebook { Name = options?.Name ?? Path.GetFileNameWithoutExtension(fullPath), FilePath = fullPath };
    }

    /// <summary>
    /// Loads a notebook from a <c>.onepkg</c> package, a root <c>.onetoc2</c> table of contents, or a notebook folder.
    /// A package path becomes the associated file for <see cref="Save(OneNoteSaveOptions?, CancellationToken)"/>.
    /// </summary>
    /// <param name="path">A <c>.onepkg</c> file, a <c>.onetoc2</c> file, or a folder holding one root table of contents.</param>
    /// <param name="options">Load settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Checked before reading.</param>
    public static OneNoteNotebook Load(string path, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OneNote, options?.OnReport, () => {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        string fullPath = Path.GetFullPath(path);
        if (Directory.Exists(fullPath) || !IsPackageFile(fullPath, options ?? new OneNoteLoadOptions())) return OneNoteNotebookReader.Read(fullPath, options);
        OneNoteNotebook notebook = OneNotePackageReader.Read(fullPath, options);
        notebook.FilePath = fullPath;
        return notebook;
    }, static value => value.Diagnostics.Select(d => d.ToOfficeDiagnostic()));

    /// <summary>
    /// Loads a notebook from a caller-owned seekable stream holding a <c>.onepkg</c> package or a root <c>.onetoc2</c>.
    /// A table of contents read from a stream cannot reach its sibling section files, so it returns the hierarchy only.
    /// </summary>
    /// <param name="stream">A readable, seekable stream. It is not disposed.</param>
    /// <param name="options">Load settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Checked before reading.</param>
    public static OneNoteNotebook Load(Stream stream, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OneNote, options?.OnReport, () => {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead || !stream.CanSeek) throw new ArgumentException("The OneNote notebook stream must be readable and seekable.", nameof(stream));
        cancellationToken.ThrowIfCancellationRequested();
        string? sourceName = options?.SourceName;
        return IsPackageStream(stream)
            ? OneNotePackageReader.Read(stream, sourceName ?? "notebook.onepkg", options)
            : OneNoteNotebookReader.Read(stream, sourceName ?? OneNoteNotebookReader.ConventionalTocName, options);
    }, static value => value.Diagnostics.Select(d => d.ToOfficeDiagnostic()));

    /// <summary>Loads a notebook on a worker thread. See <see cref="Load(string, OneNoteLoadOptions?, CancellationToken)"/>.</summary>
    public static Task<OneNoteNotebook> LoadAsync(string path, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Load(path, options, cancellationToken), cancellationToken);

    /// <summary>Loads a notebook from a caller-owned seekable stream on a worker thread.</summary>
    public static Task<OneNoteNotebook> LoadAsync(Stream stream, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Load(stream, options, cancellationToken), cancellationToken);

    /// <summary>Saves the notebook as a <c>.onepkg</c> package to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport Save(OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The notebook has no associated package file. Save to a path first."), options, cancellationToken);

    /// <summary>Saves the notebook as a <c>.onepkg</c> package, which becomes the associated file.</summary>
    /// <param name="path">Destination package path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport Save(string path, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath(PackageFormat, path, options, CountSections(), saved => OneNotePackageWriter.Serialize(this, options), cancellationToken);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the notebook as a <c>.onepkg</c> package to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport Save(Stream stream, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream(PackageFormat, stream, options, CountSections(), saved => OneNotePackageWriter.Serialize(this, options), cancellationToken);
    }

    /// <summary>Asynchronously saves the notebook as a <c>.onepkg</c> package to its associated file.</summary>
    public Task<OfficeConversionReport> SaveAsync(OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The notebook has no associated package file. Save to a path first."), options, cancellationToken);

    /// <summary>Asynchronously saves the notebook as a <c>.onepkg</c> package, which becomes the associated file.</summary>
    public async Task<OfficeConversionReport> SaveAsync(string path, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync(PackageFormat, path, options, CountSections(), saved => OneNotePackageWriter.Serialize(this, options), cancellationToken).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the notebook as a <c>.onepkg</c> package to a stream, which stays open.</summary>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync(PackageFormat, stream, options, CountSections(), saved => OneNotePackageWriter.Serialize(this, options), cancellationToken);
    }

    /// <summary>Returns the notebook as the bytes of a <c>.onepkg</c> package.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(OneNotePackageWriter.Serialize(this, options), options);
    }

    /// <summary>
    /// Publishes the notebook as a native folder of <c>.onetoc2</c> and <c>.one</c> files in a new or empty directory.
    /// The root table of contents is written last; existing files are never overwritten. The associated file does not change.
    /// </summary>
    /// <param name="directory">The notebook folder to create or populate.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport SaveToDirectory(string directory, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(directory);
        cancellationToken.ThrowIfCancellationRequested();
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var saved = new OfficeSaveReport("OneNote notebook");
            OneNoteNotebookWriter.Write(this, directory, options);
            report = saved.ToPath(directory, CountSections());
            return report;
        });
    }

    /// <summary>Asynchronously publishes the notebook as a native notebook folder. See <see cref="SaveToDirectory"/>.</summary>
    public Task<OfficeConversionReport> SaveToDirectoryAsync(string directory, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => SaveToDirectory(directory, options, cancellationToken), cancellationToken);

    /// <summary>Releases the sections the notebook holds. No source file or caller stream is retained.</summary>
    public void Dispose() {
        foreach (OneNoteSection section in EnumerateSections()) section.Dispose();
    }

    private int CountSections() => EnumerateSections().Count();

    private IEnumerable<OneNoteSection> EnumerateSections() {
        var pending = new Stack<(IReadOnlyList<OneNoteSection> Sections, IReadOnlyList<OneNoteSectionGroup> Groups, int Depth)>();
        pending.Push((Sections, SectionGroups, 0));
        while (pending.Count > 0) {
            var (sections, groups, depth) = pending.Pop();
            foreach (OneNoteSection section in sections) yield return section;
            if (depth >= OneNoteSaveOptions.MaxTraversalDepth) continue;
            foreach (OneNoteSectionGroup group in groups) pending.Push((group.Sections, group.SectionGroups, depth + 1));
        }
    }

    private static bool IsPackageFile(string path, OneNoteLoadOptions options) {
        if (string.Equals(Path.GetExtension(path), ".onepkg", StringComparison.OrdinalIgnoreCase)) return true;
        if (!File.Exists(path)) return false;
        using FileStream stream = options.OpenForRead(path);
        return IsPackageStream(stream);
    }

    private static bool IsPackageStream(Stream stream) {
        long start = stream.Position;
        try {
            var signature = new byte[4];
            int read = 0;
            while (read < signature.Length) {
                int count = stream.Read(signature, read, signature.Length - read);
                if (count == 0) break;
                read += count;
            }
            return read == 4 && signature[0] == (byte)'M' && signature[1] == (byte)'S' && signature[2] == (byte)'C' && signature[3] == (byte)'F';
        } finally {
            stream.Position = start;
        }
    }
}
