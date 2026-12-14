using OfficeIMO.Core.Internal;
using OfficeIMO.IWork.Internal;
using OfficeIMO.Internal;

namespace OfficeIMO.IWork;

/// <summary>Edits a captured native source without changing the immutable source model.</summary>
/// <remarks>Instances are not thread safe. Supported mutations are direct Keynote image moves/resizes and existing
/// Numbers numeric/boolean cells and fixed-length plain Pages body or direct Keynote text-box paragraphs in bounded modern profiles. Nested-index mutations are rejected.
/// Unchanged saves support all modern read profiles.</remarks>
public sealed partial class IWorkNativeEditSession {
    private readonly IWorkSourceDocument _source;
    private readonly Dictionary<IWorkArchiveRecord, byte[]> _payloads = new();

    internal IWorkNativeEditSession(IWorkSourceDocument source) => _source = source;

    /// <summary>Gets the immutable source snapshot used by this edit session.</summary>
    public IWorkSourceDocument Source => _source;

    /// <summary>Encodes a native ZIP package and returns its actual operation-level preservation evidence.</summary>
    internal byte[] ToBytes(out IWorkNativeSaveReport report, IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) {
        var result = IWorkPreservationPackageWriter.Write(_source, _payloads, IWorkNativeSaveOptions.Snapshot(options), cancellationToken);
        report = result.Report;
        return result.Bytes;
    }

    /// <summary>Saves the edited package back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was preserved, rewritten and left unassessed.</returns>
    public IWorkNativeSaveReport Save(IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The edit session has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Saves the edited package to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was preserved, rewritten and left unassessed.</returns>
    public IWorkNativeSaveReport Save(string path, IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "iWork", new[] { ".pages", ".numbers", ".key" });
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        RejectDirectoryMember(path);
        options = IWorkNativeSaveOptions.Snapshot(options);
        byte[] bytes = ToBytes(out IWorkNativeSaveReport report, options, cancellationToken);
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken, requireAtomicReplacement: true);
        FilePath = Path.GetFullPath(path);
        return (IWorkNativeSaveReport)report.WithOutputPath(FilePath);
    }

    /// <summary>Saves the edited package to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was preserved, rewritten and left unassessed.</returns>
    public IWorkNativeSaveReport Save(Stream stream, IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = IWorkNativeSaveOptions.Snapshot(options);
        byte[] bytes = ToBytes(out IWorkNativeSaveReport report, options, cancellationToken);
        OfficeOutputBytes.ToStream(stream, bytes, options, cancellationToken);
        return report;
    }

    /// <summary>Asynchronously saves the edited package back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was preserved, rewritten and left unassessed.</returns>
    public Task<IWorkNativeSaveReport> SaveAsync(IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The edit session has no associated path. Save to a path first."), options, cancellationToken);

    /// <summary>Asynchronously saves the edited package to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was preserved, rewritten and left unassessed.</returns>
    public async Task<IWorkNativeSaveReport> SaveAsync(string path, IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "iWork", new[] { ".pages", ".numbers", ".key" });
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        RejectDirectoryMember(path);
        options = IWorkNativeSaveOptions.Snapshot(options);
        byte[] bytes = ToBytes(out IWorkNativeSaveReport report, options, cancellationToken);
        await OfficeOutputBytes.ToPathAsync(path, bytes, options, cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
        return (IWorkNativeSaveReport)report.WithOutputPath(FilePath);
    }

    /// <summary>Asynchronously saves the edited package to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was preserved, rewritten and left unassessed.</returns>
    public async Task<IWorkNativeSaveReport> SaveAsync(Stream stream, IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = IWorkNativeSaveOptions.Snapshot(options);
        byte[] bytes = ToBytes(out IWorkNativeSaveReport report, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeOutputBytes.ToStreamAsync(stream, bytes, options, cancellationToken).ConfigureAwait(false);
        return report;
    }

    /// <summary>
    /// Returns the edited package as bytes, keeping every unmodified captured entry. <see cref="OfficeOutputOptions.OnReport"/>
    /// receives an <see cref="IWorkNativeSaveReport"/>.
    /// </summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(IWorkNativeSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            byte[] bytes = ToBytes(out IWorkNativeSaveReport saved, options, cancellationToken);
            report = saved;
            return bytes;
        });

    private void RejectDirectoryMember(string path) {
        if (_source.SourceDirectoryPath == null) return;
        string full = Path.GetFullPath(path), parent = Path.GetDirectoryName(full)!;
        string target = Path.Combine(OfficePathIdentity.ResolvePhysicalPath(parent), Path.GetFileName(full));
        if (OfficePathIdentity.IsSameOrDescendant(target, _source.SourceDirectoryPath))
            throw new InvalidOperationException("A native output cannot be published inside its captured directory source.");
    }
}

public sealed partial class IWorkSourceDocument {
    /// <summary>Starts a separate preservation-aware native edit session over this captured snapshot.</summary>
    public IWorkNativeEditSession BeginEdit() {
        if (LegacyXml != null)
            throw new NotSupportedException("Native edit and save are unavailable for iWork '09 XML packages.");
        return new(this);
    }
}
