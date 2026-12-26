namespace OfficeIMO.BrowserData;

public sealed partial class BrowserBookmarks {
    internal const string LimitOwner = "browser";

    /// <summary>Gets the file these bookmarks were loaded from or last saved to, or null.</summary>
    public string? FilePath { get; private set; }

    private BrowserBookmarkFormat _fileFormat;

    /// <summary>Loads a bookmark file.</summary>
    /// <remarks>Reads the files browsers export and store: Netscape HTML, Chromium JSON, Firefox backups and Safari property lists.</remarks>
    /// <param name="path">Source path.</param>
    /// <param name="options">Format, limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static BrowserBookmarks Load(string path, BrowserBookmarksLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(LimitOwner, options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            BrowserBookmarksLoadOptions settings = Validated(options);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
            BrowserBookmarks bookmarks = BookmarkReader.Read(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, settings.MaxInputBytes), settings, cancellationToken);
            return bookmarks.At(path, bookmarks.SourceFormat!.Value);
        }, static bookmarks => bookmarks.LoadDiagnostics);

    /// <summary>Loads bookmarks from a stream, which stays open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Format, limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static BrowserBookmarks Load(Stream stream, BrowserBookmarksLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(LimitOwner, options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            BrowserBookmarksLoadOptions settings = Validated(options);
            return BookmarkReader.Read(OfficeStreamReader.ReadAllBytes(stream, cancellationToken, settings.MaxInputBytes), settings, cancellationToken);
        }, static bookmarks => bookmarks.LoadDiagnostics);

    /// <summary>Asynchronously loads a bookmark file.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Format, limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<BrowserBookmarks> LoadAsync(string path, BrowserBookmarksLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(LimitOwner, options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            BrowserBookmarksLoadOptions settings = Validated(options);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, 81920, useAsync: true);
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, settings.MaxInputBytes).ConfigureAwait(false);
            BrowserBookmarks bookmarks = BookmarkReader.Read(bytes, settings, cancellationToken);
            return bookmarks.At(path, bookmarks.SourceFormat!.Value);
        }, static bookmarks => bookmarks.LoadDiagnostics);

    /// <summary>Asynchronously loads bookmarks from a stream, which stays open.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Format, limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<BrowserBookmarks> LoadAsync(Stream stream, BrowserBookmarksLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocumentAsync(LimitOwner, options?.OnReport, async () => {
            ArgumentNullException.ThrowIfNull(stream);
            BrowserBookmarksLoadOptions settings = Validated(options);
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, settings.MaxInputBytes).ConfigureAwait(false);
            return BookmarkReader.Read(bytes, settings, cancellationToken);
        }, static bookmarks => bookmarks.LoadDiagnostics);

    /// <summary>Saves the bookmarks back to the file they were loaded from.</summary>
    /// <remarks>To change the bookmarks of a browser profile use <see cref="BrowserProfile.PlanRestore"/>, which checks that the browser is closed.</remarks>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What the format couldn't hold.</returns>
    public OfficeConversionReport Save(BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(AssociatedPath(), options, cancellationToken);

    /// <summary>Saves the bookmarks to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path. Its extension picks the format unless the options name one.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What the format couldn't hold.</returns>
    public OfficeConversionReport Save(string path, BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) {
        BrowserBookmarksSaveOptions settings = OptionsForPath(path, options, cancellationToken);
        var saved = new OfficeSaveReport(BookmarkFindings.Format);
        byte[] bytes = Write(settings, saved, cancellationToken);
        OfficeOutputBytes.ToPath(path, bytes, settings, cancellationToken, requireAtomicReplacement: true);
        At(path, FormatOf(settings));
        return saved.ToPath(path, Nodes().LongCount());
    }

    /// <summary>Saves the bookmarks to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What the format couldn't hold.</returns>
    public OfficeConversionReport Save(Stream stream, BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        BrowserBookmarksSaveOptions settings = BrowserBookmarksSaveOptions.Snapshot(options);
        var saved = new OfficeSaveReport(BookmarkFindings.Format);
        byte[] bytes = Write(settings, saved, cancellationToken);
        OfficeOutputBytes.ToStream(stream, bytes, settings, cancellationToken);
        return saved.ToStream(FormatOf(settings).ToString(), Nodes().LongCount());
    }

    /// <summary>Asynchronously saves the bookmarks back to the file they were loaded from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What the format couldn't hold.</returns>
    public Task<OfficeConversionReport> SaveAsync(BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(AssociatedPath(), options, cancellationToken);

    /// <summary>Asynchronously saves the bookmarks to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path. Its extension picks the format unless the options name one.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What the format couldn't hold.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) {
        BrowserBookmarksSaveOptions settings = OptionsForPath(path, options, cancellationToken);
        var saved = new OfficeSaveReport(BookmarkFindings.Format);
        byte[] bytes = Write(settings, saved, cancellationToken);
        await OfficeOutputBytes.ToPathAsync(path, bytes, settings, cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        At(path, FormatOf(settings));
        return saved.ToPath(path, Nodes().LongCount());
    }

    /// <summary>Asynchronously saves the bookmarks to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What the format couldn't hold.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        BrowserBookmarksSaveOptions settings = BrowserBookmarksSaveOptions.Snapshot(options);
        var saved = new OfficeSaveReport(BookmarkFindings.Format);
        byte[] bytes = Write(settings, saved, cancellationToken);
        await OfficeOutputBytes.ToStreamAsync(stream, bytes, settings, cancellationToken).ConfigureAwait(false);
        return saved.ToStream(FormatOf(settings).ToString(), Nodes().LongCount());
    }

    /// <summary>Writes the bookmarks to a byte array.</summary>
    /// <param name="options">Save settings, or null for the defaults. <see cref="OfficeOutputOptions.OnReport"/> receives what the format couldn't hold.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    public byte[] ToBytes(BrowserBookmarksSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            BrowserBookmarksSaveOptions settings = BrowserBookmarksSaveOptions.Snapshot(options);
            var saved = new OfficeSaveReport(BookmarkFindings.Format);
            byte[] bytes = OfficeOutputBytes.Check(Write(settings, saved, cancellationToken), settings);
            report = saved.ToStream(FormatOf(settings).ToString(), Nodes().LongCount());
            return bytes;
        });

    private byte[] Write(BrowserBookmarksSaveOptions settings, OfficeSaveReport saved, CancellationToken cancellationToken) {
        var findings = new BookmarkFindings();
        byte[] bytes = BookmarkWriter.Write(this, FormatOf(settings), findings, cancellationToken, settings);
        saved.Add(findings.Diagnostics);
        saved.ThrowIfRefused(settings.LossPolicy, "The bookmarks hold content that " + FormatOf(settings) + " can't.");
        return bytes;
    }

    private BrowserBookmarkFormat FormatOf(BrowserBookmarksSaveOptions settings) => settings.Format ?? WritableSourceFormat ?? BrowserBookmarkFormat.NetscapeHtml;

    private BrowserBookmarkFormat? WritableSourceFormat => SourceFormat == BrowserBookmarkFormat.SafariPropertyList ? null : SourceFormat;

    private string AssociatedPath() => FilePath ?? throw new InvalidOperationException("The bookmarks have no associated file. Pass a path or a stream.");

    private BrowserBookmarksSaveOptions OptionsForPath(string path, BrowserBookmarksSaveOptions? options, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        BrowserBookmarksSaveOptions settings = BrowserBookmarksSaveOptions.Snapshot(options);
        // The associated file keeps the format it already has, whatever its name.
        BrowserBookmarkFormat? current = FilePath != null && OfficePathIdentity.AreEquivalent(path, FilePath) ? _fileFormat : null;
        if (current == BrowserBookmarkFormat.SafariPropertyList || Path.GetExtension(path).Equals(".plist", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException("Safari property lists can't be written. Save Netscape HTML and import it in Safari.");
        IReadOnlyList<BrowserBookmarkFormat>? named = BookmarkWriter.FormatsOf(Path.GetExtension(path));
        if (named == null) OfficeDestinationFormat.RequireExtension(path, "bookmarks", BookmarkWriter.Extensions, FilePath);
        else if (settings.Format is { } format && format != current && !named.Contains(format))
            throw new NotSupportedException($"Cannot save {format} to a '{Path.GetExtension(path)}' destination.");
        settings.Format ??= current ?? (named == null || WritableSourceFormat is { } source && named.Contains(source) ? FormatOf(settings) : named[0]);
        return settings;
    }

    private static BrowserBookmarksLoadOptions Validated(BrowserBookmarksLoadOptions? options) => (options ?? new BrowserBookmarksLoadOptions()).Snapshot();

    private BrowserBookmarks At(string path, BrowserBookmarkFormat format) {
        (FilePath, _fileFormat) = (Path.GetFullPath(path), format);
        return this;
    }
}
