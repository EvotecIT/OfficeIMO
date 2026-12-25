using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>
/// Recovers readable items from damaged Outlook Express DBX databases and Outlook for Mac OLM archives that the
/// normal readers reject. Each item is written independently with a provenance manifest; the source is never
/// modified and nothing is written outside the destination directory.
/// </summary>
internal static class EmailStoreSalvage {
    internal const string ManifestFileName = "officeimo-email-store-salvage.tsv";

    internal static EmailStoreSalvageReport Recover(Stream source, string? sourceName, string? sourcePath,
        string destinationDirectory, EmailStoreSalvageOptions? options, EmailStoreFormat format,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(destinationDirectory);
        if (!source.CanRead || !source.CanSeek)
            throw new ArgumentException("Salvage requires a readable, seekable source stream.", nameof(source));
        EmailStoreSalvageOptions effective = EmailStoreSalvageOptions.Snapshot(options);
        string root = Path.GetFullPath(destinationDirectory);
        // The destination may hold the source file; each artifact path is checked against the source itself.
        if (sourcePath != null && EmailStorePathIdentity.IsSameOrDescendant(root, sourcePath))
            throw new InvalidOperationException("Salvage cannot use its source file as the destination directory.");
        long length = source.Length;
        if (length > effective.LoadOptions.MaxInputBytes)
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxInputBytes),
                length, effective.LoadOptions.MaxInputBytes);
        Directory.CreateDirectory(root);

        long originalPosition = source.Position;
        try {
            var output = new EmailStoreSalvageWriter(root, effective, sourcePath);
            EmailStoreSalvageReport report = format == EmailStoreFormat.Dbx
                ? new DbxSalvage(source, sourceName, effective, output, cancellationToken).Run()
                : new OlmSalvage(source, sourceName, effective, output, cancellationToken).Run();
            output.ReportCompleted();
            return report;
        } finally {
            source.Position = originalPosition;
        }
    }
}

/// <summary>Writes salvaged artifacts and the provenance manifest strictly inside one destination root.</summary>
internal sealed class EmailStoreSalvageWriter {
    private readonly EmailStoreSalvageOptions _options;
    private readonly EmailDocumentWriter _writer;

    private readonly string? _sourcePath;
    private readonly OfficeFileCommit.ConflictPolicy _conflict;
    private int _files;
    private long _bytes;

    internal EmailStoreSalvageWriter(string root, EmailStoreSalvageOptions options, string? sourcePath) {
        Root = root;
        _sourcePath = sourcePath == null ? null : Path.GetFullPath(sourcePath);
        _options = options;
        _conflict = OfficeFileCommit.ConflictPolicy.ForSave(options.FileConflict, nameof(options.FileConflict));
        _writer = new EmailDocumentWriter(options.MessageOptions);
    }

    internal string Root { get; }

    /// <summary>
    /// Creates a hidden spill file inside the destination root for raw or rebuilt source data. It holds mailbox
    /// content, so only the current user can open it; a committed spill gets the destination's normal permissions.
    /// </summary>
    internal FileStream CreateSpill(string extension, bool deleteOnClose) => CreateSpill(extension, deleteOnClose, out _);

    /// <summary>
    /// Creates a spill file and returns its path. The owner-only file is opened from a native handle, so on .NET
    /// Framework the stream's <see cref="FileStream.Name"/> does not carry the path.
    /// </summary>
    internal FileStream CreateSpill(string extension, bool deleteOnClose, out string path) {
        path = Path.Combine(Root, ".officeimo-salvage-" + Guid.NewGuid().ToString("N") + extension);
        return OfficeTemporaryFile.CreateAtPath(path, 64 * 1024,
            deleteOnClose ? FileOptions.DeleteOnClose : FileOptions.None);
    }

    internal string ResolvePath(EmailStoreExportPathBuilder paths, EmailStoreItemReference reference,
        string? subject, EmailFileFormat format) {
        string path = Path.GetFullPath(paths.GetItemPath(reference, subject, format));
        if (!EmailStorePathIdentity.IsSameOrDescendant(path, Root) ||
            string.Equals(path, Root, StringComparison.Ordinal))
            throw new InvalidOperationException("A salvage artifact path resolved outside the destination directory.");
        if (_sourcePath != null && EmailStorePathIdentity.AreEquivalent(path, _sourcePath))
            throw new IOException("A salvage artifact path would replace the source file.");
        return path;
    }

    /// <summary>Moves a completed spill file to its destination; returns false when the destination exists.</summary>
    internal bool CommitRaw(string spillPath, string path, string itemId, ICollection<EmailDiagnostic> diagnostics) {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        if (File.Exists(path) && _options.FileConflict == OfficeFileConflictPolicy.Fail) {
            diagnostics.Add(DestinationExists(path, itemId));
            return false;
        }
        long bytes = new FileInfo(spillPath).Length;
        EnsureFits(bytes);
        OfficeFileCommit.CommitTemporaryFile(spillPath, path, _conflict);
        Written(path, bytes);
        return true;
    }

    /// <summary>Serializes a projected document; returns the bytes written, or -1 when nothing was committed.</summary>
    internal long WriteDocument(EmailDocument document, string path, EmailFileFormat format, string itemId,
        ICollection<EmailDiagnostic> diagnostics) {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        if (File.Exists(path) && _options.FileConflict == OfficeFileConflictPolicy.Fail) {
            diagnostics.Add(DestinationExists(path, itemId));
            return -1;
        }
        string? temporaryPath = OfficeFileCommit.CreateStagingPath(path);
        try {
            EmailSaveReport result;
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                result = _writer.Write(document, stream, format);
                stream.Flush();
            }
            foreach (EmailDiagnostic diagnostic in result.NativeDiagnostics) {
                diagnostics.Add(diagnostic.InStore(diagnostic.Location == null ? itemId : itemId + "/" + diagnostic.Location));
            }
            if (result.HasErrors) return -1;
            EnsureFits(result.BytesWritten);
            OfficeFileCommit.CommitTemporaryFile(temporaryPath, path, _conflict);
            temporaryPath = null;
            Written(path, result.BytesWritten);
            return result.BytesWritten;
        } finally {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    /// <summary>Refuses a file that MaxOutputBytes has no room for. Its item is then reported as not recovered.</summary>
    private void EnsureFits(long bytes) {
        if (bytes > _options.MaxOutputBytes - _bytes)
            throw EmailStoreLimit.Exceeded(nameof(_options.MaxOutputBytes), _bytes + bytes, _options.MaxOutputBytes);
    }

    private void Written(string path, long bytes) {
        _files++;
        _bytes += bytes;
        _options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Rendering, _files, destinationPath: path, completedBytes: _bytes));
    }

    internal void ReportCompleted() => _options.Progress?.Report(new OfficeProgress(OfficeProgressStage.Completed, _files, _files,
        destinationPath: Root, completedBytes: _bytes));

    internal string? WriteManifest(IReadOnlyList<EmailStoreSalvageEntry> entries,
        ICollection<EmailDiagnostic> diagnostics) {
        if (!_options.WriteManifest) return null;
        string path = Path.Combine(Root, EmailStoreSalvage.ManifestFileName);
        if (_sourcePath != null && EmailStorePathIdentity.AreEquivalent(path, _sourcePath)) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_SALVAGE_MANIFEST_IS_SOURCE",
                "The salvage manifest path is the source file, so no manifest was written.",
                OfficeDiagnosticSeverity.Error, path));
            return null;
        }
        if (File.Exists(path) && _options.FileConflict == OfficeFileConflictPolicy.Fail) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_SALVAGE_MANIFEST_EXISTS",
                "The salvage manifest already exists and FileConflict is Fail.",
                OfficeDiagnosticSeverity.Warning, path));
            return null;
        }
        // Source-level findings (limits, unreadable structures, incomplete discovery) follow the item rows.
        EmailDiagnostic[] source = diagnostics.Where(static diagnostic =>
            diagnostic.Severity != OfficeDiagnosticSeverity.Information).ToArray();
        string? temporaryPath = OfficeFileCommit.CreateStagingPath(path);
        try {
            using (var stream = new FileStream(temporaryPath, FileMode.CreateNew, FileAccess.Write, FileShare.Read))
            using (var writer = new StreamWriter(stream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false))) {
                writer.WriteLine("ItemId\tStatus\tKind\tSourceLocation\tSourceOffset\tRecoveredBytes\tDeclaredBytes\tInActiveIndex\tDamageOffset\tDamageCode\tBytesWritten\tRelativePath\tDiagnosticCount");
                foreach (EmailStoreSalvageEntry entry in entries) {
                    writer.WriteLine(string.Join("\t",
                        Escape(entry.ItemId.Value),
                        entry.Status.ToString(),
                        entry.Kind?.ToString() ?? string.Empty,
                        Escape(entry.SourceLocation),
                        Offset(entry.SourceOffset),
                        entry.RecoveredBytes.ToString(CultureInfo.InvariantCulture),
                        entry.DeclaredBytes?.ToString(CultureInfo.InvariantCulture) ?? string.Empty,
                        entry.IsInActiveIndex.HasValue ? (entry.IsInActiveIndex.Value ? "true" : "false") : string.Empty,
                        Offset(entry.DamageOffset),
                        entry.DamageCode ?? string.Empty,
                        entry.BytesWritten.ToString(CultureInfo.InvariantCulture),
                        Escape(entry.DestinationPath == null ? string.Empty : RelativePath(entry.DestinationPath)),
                        entry.Diagnostics.Count.ToString(CultureInfo.InvariantCulture)));
                }
                foreach (EmailDiagnostic diagnostic in source) {
                    writer.WriteLine(string.Join("\t",
                        Escape("source:" + diagnostic.Code),
                        diagnostic.Severity.ToString(),
                        string.Empty,
                        Escape(diagnostic.Location ?? string.Empty),
                        string.Empty, string.Empty, string.Empty, string.Empty,
                        Offset(diagnostic.ByteOffset),
                        diagnostic.Code,
                        string.Empty, string.Empty, "1"));
                }
            }
            OfficeFileCommit.CommitTemporaryFile(temporaryPath, path, _conflict);
            temporaryPath = null;
            return path;
        } catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException) {
            diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_SALVAGE_MANIFEST_FAILED", exception.Message,
                OfficeDiagnosticSeverity.Error, path));
            return null;
        } finally {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    private string RelativePath(string path) =>
        path.Substring(Root.Length).TrimStart(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);

    private static string Offset(long? value) =>
        value.HasValue ? "0x" + value.Value.ToString("x", CultureInfo.InvariantCulture) : string.Empty;

    private static string Escape(string value) => value.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');

    private static EmailDiagnostic DestinationExists(string path, string itemId) =>
        EmailDiagnostic.ForStore("EMAIL_STORE_SALVAGE_DESTINATION_EXISTS",
            "The destination artifact already exists and FileConflict is Fail.",
            OfficeDiagnosticSeverity.Error, itemId + " -> " + path);
}
