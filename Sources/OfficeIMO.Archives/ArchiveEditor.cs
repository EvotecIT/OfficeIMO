using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Edits a ZIP, TAR (plain or compressed) or 7z file in place: the result is built beside it and committed
/// atomically, and only if the original is unchanged by then.</summary>
public static class ArchiveEditor {
    /// <summary>Applies the edits that <paramref name="configure"/> records against the archive's current entries.</summary>
    /// <remarks>ZIP members that are kept or renamed retain their compressed bytes, descriptors and times, in any compression
    /// method the reader supports, with or without ZipCrypto or WinZip AES. The archive comment is kept, and padding after it
    /// is left out. ZIPs with a central-directory digital signature or other data after their comment are refused. TAR and 7z archives are rewritten in the same format: member
    /// content, names, modification times and Unix modes are kept, and so are TAR symbolic and hard links and each TAR member's
    /// extended attributes and other pax records. Owners and global pax records are not. Archives holding special files, 7z links or encrypted 7z content are refused. Additions and replacements are
    /// written with <paramref name="options"/>. Cancellation before publication leaves the original file in place.</remarks>
    /// <param name="path">The archive to edit.</param>
    /// <param name="configure">Records the edits against <see cref="ArchiveEdits.Names"/>.</param>
    /// <param name="options">Settings for written members: shared options or the format's own options class.</param>
    /// <param name="readerOptions">Limits for reading the original archive.</param>
    /// <param name="cancellationToken">Cancels the edit before publication.</param>
    /// <exception cref="NotSupportedException">The archive is not ZIP, TAR or 7z, holds entries that cannot be kept, or is an
    /// encrypted 7z, which the 7z writer could not keep encrypted.</exception>
    /// <exception cref="IOException">The archive changed while it was being edited.</exception>
    public static void Update(string path, Action<ArchiveEdits> configure,
        ArchiveWriterOptions? options = null, ArchiveReaderOptions? readerOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(configure);
        cancellationToken.ThrowIfCancellationRequested();
        string target = Path.GetFullPath(path);
        ArchivePaths.RejectLinks(target);
        ArchiveWriterOptions settings = ArchiveWriterOptions.Snapshot(options);
        if (settings.VolumeSize != null) throw new ArgumentException("An edited archive is written as one file, so VolumeSize must stay null.", nameof(options));
        if (settings.FileConflict != OfficeFileConflictPolicy.Replace)
            throw new ArgumentException("An edit replaces the archive it was given, so FileConflict must stay Replace.", nameof(options));
        EditProgress? progress = settings.Progress == null ? null : new EditProgress(settings.Progress);
        settings.Progress = progress;
        readerOptions ??= new ArchiveReaderOptions();
        ArchiveLimits limits = ArchiveReader.CreateLimits(readerOptions);
        string temporaryPath = string.Empty;
        try {
            byte[] originalHash;
            Stream snapshot;
            using (var input = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                ArchiveLimits.Check(input.Length, limits.Input, nameof(ArchiveReaderOptions.MaxInputBytes));
                snapshot = ArchiveFormatReader.Snapshot(input, limits, cancellationToken);
            }
            using (Stream source = snapshot) {
                originalHash = Hash(source, cancellationToken);
                source.Position = 0;
                // Formats without a signature, such as Brotli-compressed TAR, are recognized from the file name instead.
                bool zip;
                try {
                    zip = ArchiveExtractor.Detect(source, cancellationToken) == ArchiveFormatKind.Zip;
                } catch (NotSupportedException) {
                    zip = false;
                }
                source.Position = 0;
                bool written = zip
                    ? UpdateZip(source, target, configure, settings, limits, out temporaryPath, cancellationToken)
                    : Rewrite(source, target, Path.GetFileName(target), configure, settings, readerOptions, out temporaryPath, cancellationToken);
                if (!written) return;
            }

            cancellationToken.ThrowIfCancellationRequested();
            ArchivePaths.RejectLinks(target);
            bool installed = OfficeFileCommit.TryCommitTemporaryFileAtomicallyIfDestinationUnchanged(temporaryPath, target, displaced => {
                using var original = new FileStream(displaced, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                // Commit has started. Verify the displaced file even if the caller cancels while replacement is resolving.
                return Hash(original, CancellationToken.None).SequenceEqual(originalHash);
            });
            if (!installed) throw new IOException("The archive changed while it was being edited. Reopen it and retry the update.");
            progress?.ReportCompleted(target);
        } finally {
            if (temporaryPath.Length != 0) OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    /// <summary>Holds back the writer's completion report, because an edit is complete only once it replaced the archive.</summary>
    private sealed class EditProgress(IProgress<OfficeProgress> target) : IProgress<OfficeProgress> {
        private OfficeProgress? _completed;

        public void Report(OfficeProgress value) {
            if (value.Stage == OfficeProgressStage.Completed) _completed = value;
            else target.Report(value);
        }

        internal void ReportCompleted(string path) {
            if (_completed != null) target.Report(new OfficeProgress(OfficeProgressStage.Completed, _completed.CompletedCount,
                _completed.TotalCount, destinationPath: path, completedBytes: _completed.CompletedBytes));
        }
    }

    private static bool UpdateZip(Stream source, string target, Action<ArchiveEdits> configure, ArchiveWriterOptions options,
        ArchiveLimits limits, out string temporaryPath, CancellationToken cancellationToken) {
        temporaryPath = string.Empty;
        var records = ZipArchiveContent.ReadDirectory(source, limits, cancellationToken, out var directory, limits.Metadata);
        var names = new string[records.Count];
        for (int i = 0; i < records.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            names[i] = ArchiveZipNames.List(records[i], limits.ZipLegacyCodePage, out _);
        }

        var edits = new ArchiveEdits(names);
        configure(edits);
        cancellationToken.ThrowIfCancellationRequested();
        if (!edits.HasChanges) return false;
        if (directory.HasDirectorySignature)
            throw new NotSupportedException("A ZIP with a central-directory digital signature cannot be updated.");
        long end = directory.CommentOffset + directory.CommentLength;
        // Reading accepts bytes after the end record. Padding is left out; anything else could be data worth keeping.
        if (ZipArchiveWriter.ReadAt(source, end, checked((int)(source.Length - end)), cancellationToken)
            .Any(value => value is not (0 or (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n' or 0x1a)))
            throw new NotSupportedException("A ZIP with data after its end record and comment cannot be updated.");
        ArchiveLimits.Check(edits.ResultCount, limits.Entries, nameof(ArchiveReaderOptions.MaxEntryCount));

        using var destination = OfficeFileCommit.CreateTemporaryFile(target, FileOptions.SequentialScan, out temporaryPath);
        using var output = new ArchiveOutputStream(destination, leaveOpen: true, options.MaxOutputBytes);
        using var writer = new ZipArchiveWriter(output, ArchiveWriter.Specific<ZipArchiveWriterOptions>(options, ArchiveFormat.Zip), leaveOpen: true);
        try {
            writer.SetArchiveComment(ZipArchiveWriter.ReadAt(source, directory.CommentOffset, directory.CommentLength, cancellationToken));
            long[] localOffsets = records.Select(record => record.LocalHeaderOffset).OrderBy(offset => offset).ToArray();
            for (int ordinal = 0; ordinal < records.Count; ordinal++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (edits.Changes.TryGetValue(ordinal, out var edit)) {
                    if (edit.Remove) continue;
                    if (edit.Replacement != null) {
                        writer.Add(edit.Replacement, cancellationToken);
                        continue;
                    }
                }
                var record = records[ordinal];
                int localIndex = Array.BinarySearch(localOffsets, record.LocalHeaderOffset);
                if ((localIndex > 0 && localOffsets[localIndex - 1] == record.LocalHeaderOffset)
                    || (localIndex + 1 < localOffsets.Length && localOffsets[localIndex + 1] == record.LocalHeaderOffset))
                    throw ArchiveCorruption.Create("Several ZIP records reference the same local header.");
                long upperBound = localIndex + 1 < localOffsets.Length ? localOffsets[localIndex + 1] : record.PayloadUpperBound;
                writer.CopyRawMember(source, record, names[ordinal], edit.NewName, upperBound, limits.ZipLegacyCodePage, cancellationToken);
            }
            foreach (ArchiveWriteEntry addition in edits.Additions) {
                cancellationToken.ThrowIfCancellationRequested();
                writer.Add(addition, cancellationToken);
            }
            writer.Complete();
        } catch {
            writer.Abandon();
            throw;
        }
        return true;
    }

    private static bool Rewrite(Stream source, string target, string sourceName, Action<ArchiveEdits> configure,
        ArchiveWriterOptions options, ArchiveReaderOptions readerOptions, out string temporaryPath, CancellationToken cancellationToken) {
        temporaryPath = string.Empty;
        using ArchiveReader reader = ArchiveReader.Open(source, readerOptions, cancellationToken, sourceName);
        ArchiveFormat format = reader.Format;
        if (format.Container is not (ArchiveContainer.Tar or ArchiveContainer.SevenZip))
            throw new NotSupportedException("ZIP, TAR and 7z archives can be edited, not " + format + ".");
        // A rewrite would decrypt the members and could leave the protected content readable, so encrypted sources are refused.
        if (reader.HasEncryptedSevenZipFolders)
            throw new NotSupportedException("Encrypted 7z archives cannot be edited, because the rewritten archive would not be encrypted.");
        IReadOnlyList<ArchiveEntry> entries = reader.Entries;
        ArchiveEntry? unsupported = entries.FirstOrDefault(entry => entry.Kind is not (ArchiveEntryKind.File or ArchiveEntryKind.Directory)
            && !(entry.Kind is ArchiveEntryKind.SymbolicLink or ArchiveEntryKind.HardLink && entry.LinkTarget != null));
        if (unsupported != null)
            throw new NotSupportedException("The archive holds a " + unsupported.Kind + " entry (" + unsupported.Path + ") that an edit cannot keep.");

        var edits = new ArchiveEdits(entries.Select(entry => entry.Kind == ArchiveEntryKind.Directory ? entry.Path + "/" : entry.Path).ToArray());
        configure(edits);
        cancellationToken.ThrowIfCancellationRequested();
        if (!edits.HasChanges) return false;

        using var destination = OfficeFileCommit.CreateTemporaryFile(target, FileOptions.SequentialScan, out temporaryPath);
        using (ArchiveWriter writer = ArchiveWriter.Create(destination, format, ArchiveWriterOptions.LeavingOpen(options))) {
            try {
                for (int ordinal = 0; ordinal < entries.Count; ordinal++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    ArchiveEntry entry = entries[ordinal];
                    edits.Changes.TryGetValue(ordinal, out var edit);
                    if (edit.Remove) continue;
                    if (edit.Replacement != null) {
                        writer.Add(edit.Replacement, cancellationToken);
                        continue;
                    }
                    string path = edit.NewName ?? entry.Path;
                    int? mode = entry.UnixMode & 0xFFF;
                    ArchiveWriteEntry kept = entry.Kind switch {
                        ArchiveEntryKind.Directory => ArchiveWriteEntry.Directory(path, entry.LastWriteTime, mode),
                        ArchiveEntryKind.SymbolicLink => ArchiveWriteEntry.SymbolicLink(path, entry.LinkTarget!, entry.LastWriteTime),
                        ArchiveEntryKind.HardLink => ArchiveWriteEntry.HardLink(path, entry.LinkTarget!, entry.LastWriteTime),
                        _ => ArchiveWriteEntry.File(path, () => reader.OpenRead(entry.Ordinal, cancellationToken), entry.LastWriteTime, mode)
                    };
                    writer.Add(kept.WithTarExtensions(reader.TarExtensions(entry.Ordinal)), cancellationToken);
                }
                foreach (ArchiveWriteEntry addition in edits.Additions) writer.Add(addition, cancellationToken);
                writer.Complete();
            } catch {
                writer.Abandon();
                throw;
            }
        }
        return true;
    }

    private static byte[] Hash(Stream source, CancellationToken token) {
        source.Position = 0;
        using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        var buffer = new byte[81920];
        while (true) {
            token.ThrowIfCancellationRequested();
            int count = source.Read(buffer, 0, buffer.Length);
            if (count == 0) return hash.GetHashAndReset();
            hash.AppendData(buffer, 0, count);
        }
    }
}

/// <summary>Edits to an archive, keyed by each original entry's zero-based ordinal.</summary>
public sealed class ArchiveEdits {
    internal ArchiveEdits(string[] names) => Names = Array.AsReadOnly(names);

    /// <summary>Member names in the archive's original order. Directory names end in a separator.</summary>
    public IReadOnlyList<string> Names { get; }

    internal bool HasChanges => Changes.Count != 0 || Additions.Count != 0;
    internal int ResultCount => Names.Count - Changes.Values.Count(change => change.Remove) + Additions.Count;
    internal Dictionary<int, (bool Remove, string? NewName, ArchiveWriteEntry? Replacement)> Changes { get; } = new();
    internal List<ArchiveWriteEntry> Additions { get; } = new();

    /// <summary>Appends an authored file or directory after the retained members.</summary>
    public void Add(ArchiveWriteEntry entry) {
        ArgumentNullException.ThrowIfNull(entry);
        Additions.Add(entry);
    }

    /// <summary>Removes the original entry at this ordinal. Removing a directory record leaves its child entries in place.</summary>
    public void Remove(int ordinal) => Set(ordinal, (true, null, null));

    /// <summary>Renames the original entry. ZIP members keep their compressed bytes. Renaming a directory record leaves its child names unchanged.</summary>
    public void Rename(int ordinal, string path) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        Set(ordinal, (false, path, null));
    }

    /// <summary>Replaces the original entry with an authored file or directory at its position relative to retained entries.</summary>
    public void Replace(int ordinal, ArchiveWriteEntry entry) {
        ArgumentNullException.ThrowIfNull(entry);
        Set(ordinal, (false, null, entry));
    }

    private void Set(int ordinal, (bool Remove, string? NewName, ArchiveWriteEntry? Replacement) edit) {
        ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Names.Count);
        if (Changes.ContainsKey(ordinal)) throw new ArgumentException("Only one edit may target an original entry.", nameof(ordinal));
        Changes.Add(ordinal, edit);
    }
}
