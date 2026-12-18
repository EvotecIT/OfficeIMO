using OfficeIMO.Core.Internal;

namespace OfficeIMO.OneNote;

public sealed partial class OneNoteSection {
    private System.IO.Stream? _destinationStream;

    internal OneNoteSection() { }

    /// <summary>Gets the associated filesystem path, separate from package-entry provenance in SourcePath.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates an empty native section in memory.</summary>
    public static OneNoteSection Create(OneNoteCreateOptions? options = null) => new OneNoteSection { Name = options?.Name ?? string.Empty };

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static OneNoteSection Create(System.IO.Stream stream, OneNoteCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty section associated with a path without writing it.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static OneNoteSection Create(string path, OneNoteCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        return new OneNoteSection { Name = options?.Name ?? string.Empty, FilePath = Path.GetFullPath(path) };
    }

    /// <summary>Loads a native section and associates its filesystem path for subsequent saves.</summary>
    /// <param name="path">The section file to read.</param>
    /// <param name="options">Load settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Checked before reading and between reading the revision store and building the model.</param>
    public static OneNoteSection Load(string path, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) => OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OneNote, options?.OnReport, () => {
        var section = OneNoteSectionReader.Read(path, options, cancellationToken);
        section.FilePath = Path.GetFullPath(path);
        return section;
    }, static value => value.Diagnostics.Select(d => d.ToOfficeDiagnostic()));

    /// <summary>Loads a native section from a caller-owned seekable stream, without a path association.</summary>
    /// <param name="stream">A readable, seekable stream. It is not disposed.</param>
    /// <param name="options">Load settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Checked before reading and between reading the revision store and building the model.</param>
    public static OneNoteSection Load(Stream stream, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.OneNote, options?.OnReport, () => OneNoteSectionReader.Read(stream, options, cancellationToken), static value => value.Diagnostics.Select(d => d.ToOfficeDiagnostic()));

    /// <summary>Loads a native section on a worker thread and associates its filesystem path for subsequent saves.</summary>
    public static Task<OneNoteSection> LoadAsync(string path, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Load(path, options, cancellationToken), cancellationToken);

    /// <summary>Loads a native section from a caller-owned seekable stream on a worker thread.</summary>
    public static Task<OneNoteSection> LoadAsync(Stream stream, OneNoteLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Load(stream, options, cancellationToken), cancellationToken);

    /// <summary>Saves the section back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport Save(OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The section has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Saves the section to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport Save(string path, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("OneNote", path, options, Pages.Count, saved => OneNoteSectionWriter.WriteForFile(this, path, options, cancellationToken), cancellationToken, requireAtomicReplacement: true);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the section to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public OfficeConversionReport Save(Stream stream, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("OneNote", stream, options, Pages.Count, saved => OneNoteSectionWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the section back to its associated file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public Task<OfficeConversionReport> SaveAsync(OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The section has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Asynchronously saves the section to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("OneNote", path, options, Pages.Count, saved => OneNoteSectionWriter.WriteForFile(this, path, options, cancellationToken), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the section to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written. A save that cannot write the content throws.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("OneNote", stream, options, Pages.Count, saved => OneNoteSectionWriter.Write(this, options, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the section as the bytes of a <c>.one</c> file.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(OneNoteSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = OneNoteSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(OneNoteSectionWriter.Write(this, options, cancellationToken), options);
    }

    /// <summary>Completes this managed section's lifetime; no source file or caller stream is retained.</summary>
    public void Dispose() { }
}
