using OfficeIMO.Core.Internal;

namespace OfficeIMO.Rtf;

public sealed partial class RtfDocument : IOfficeDocument {
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Rtf;

    private System.IO.Stream? _destinationStream;

    /// <summary>Gets the associated destination set by path creation, loading or a successful file save.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">What the document starts with, or <see langword="null"/> for the defaults.</param>
    public static RtfDocument Create(System.IO.Stream stream, RtfCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty document associated with a path, without writing it.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">What the document starts with, or <see langword="null"/> for the defaults.</param>
    public static RtfDocument Create(string path, RtfCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        RtfDocument document = Create(options);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Releases the document without saving. The in-memory model owns no external resources.</summary>
    public void Dispose() {
    }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(RtfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(GetAssociatedPath(), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = RtfSaveOptions.CreateEffective(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("RTF", path, options, Blocks.Count, saved => EncodeFile(options, saved, cancellationToken), cancellationToken);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.SaveToStream("RTF", stream, options, Blocks.Count, saved => Encode(options, saved, cancellationToken), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(RtfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(GetAssociatedPath(), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = RtfSaveOptions.CreateEffective(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("RTF", path, options, Blocks.Count, saved => EncodeFile(options, saved, cancellationToken), cancellationToken).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.SaveToStreamAsync("RTF", stream, options, Blocks.Count, saved => Encode(options, saved, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(RtfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = RtfSaveOptions.CreateEffective(options);
        return OfficeOutputBytes.Check(Encode(options, new OfficeSaveReport("RTF"), cancellationToken), options);
    }

    private string GetAssociatedPath() => FilePath ?? throw new InvalidOperationException("The document has no associated path. Supply a destination to Save.");
}
