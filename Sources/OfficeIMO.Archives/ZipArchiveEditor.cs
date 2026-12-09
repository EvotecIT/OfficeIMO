using System.Security.Cryptography;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>Edits one ZIP file by building a complete replacement beside it and committing it atomically.</summary>
public static class ZipArchiveEditor {
    /// <summary>Configures edits against the exact central-directory inventory being updated.
    /// Retained members use supported ZIP flags and stored, Deflate, or unencrypted bzip2, Zstandard or XZ compression.
    /// Stored and Deflate members may use ZipCrypto or WinZip AES.
    /// Unchanged and renamed members retain their compressed payload and descriptor bytes. Additions and replacements
    /// use <see cref="ZipArchiveWriter"/>. Archives with a central-directory digital signature require a separate signing
    /// workflow. The editor preserves the declared archive comment and refuses to rewrite ZIPs with bytes after it.
    /// Cancellation before publication leaves the original file available.</summary>
    public static void Update(string archivePath, Action<ZipArchiveEdits> configure,
        ZipArchiveWriterOptions? options = null, ArchiveInspectionOptions? inputOptions = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(archivePath);
        ArgumentNullException.ThrowIfNull(configure);
        cancellationToken.ThrowIfCancellationRequested();
        string target = Path.GetFullPath(archivePath);
        ArchivePaths.RejectLinks(target);
        ArchiveLimits limits = ArchiveInspector.CreateLimits(inputOptions ?? new ArchiveInspectionOptions());
        string temporaryPath = string.Empty;
        try {
            byte[] originalHash;
            Stream snapshot;
            using (var input = new FileStream(target, FileMode.Open, FileAccess.Read, FileShare.Read)) {
                ArchiveLimits.Check(input.Length, limits.Input, nameof(ArchiveInspectionOptions.MaxInputBytes));
                snapshot = ArchiveFormatReader.Snapshot(input, limits, cancellationToken);
            }
            using (Stream source = snapshot) {
                if (ArchiveExtractor.Detect(source, cancellationToken) != ArchiveFormatKind.Zip)
                    throw new NotSupportedException("A ZIP archive is required.");
                originalHash = Hash(source, cancellationToken);
                var records = ZipArchiveContent.ReadDirectory(source, limits, cancellationToken, out var directory, limits.Metadata);
                var names = new string[records.Count];
                for (int i = 0; i < records.Count; i++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    names[i] = ArchiveZipNames.Decode(records[i], limits.ZipLegacyCodePage);
                }

                var edits = new ZipArchiveEdits(names);
                configure(edits);
                cancellationToken.ThrowIfCancellationRequested();
                if (edits.Changes.Count == 0 && edits.Additions.Count == 0) return;
                if (directory.HasDirectorySignature)
                    throw new NotSupportedException("A ZIP with a central-directory digital signature cannot be updated.");
                if (directory.CommentOffset + directory.CommentLength != source.Length)
                    throw new NotSupportedException("A ZIP with bytes after its end record and comment cannot be updated.");
                int resultCount = records.Count - edits.Changes.Values.Count(change => change.Remove) + edits.Additions.Count;
                ArchiveLimits.Check(resultCount, limits.Entries, nameof(ArchiveInspectionOptions.MaxEntryCount));

                using var destination = OfficeFileCommit.CreateTemporaryFile(target, FileOptions.SequentialScan, out temporaryPath);
                using var writer = new ZipArchiveWriter(destination, options, leaveOpen: true);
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
                        throw new ArchiveCorruptionException("Several ZIP records reference the same local header.");
                    long upperBound = localIndex + 1 < localOffsets.Length ? localOffsets[localIndex + 1] : record.PayloadUpperBound;
                    writer.CopyRawMember(source, record, names[ordinal], edit.NewName, upperBound, limits.ZipLegacyCodePage, cancellationToken);
                }
                foreach (ArchiveWriteEntry addition in edits.Additions) {
                    cancellationToken.ThrowIfCancellationRequested();
                    writer.Add(addition, cancellationToken);
                }
                writer.Finish();
            }

            cancellationToken.ThrowIfCancellationRequested();
            ArchivePaths.RejectLinks(target);
            bool installed = OfficeFileCommit.TryCommitTemporaryFileAtomicallyIfDestinationUnchanged(temporaryPath, target, displaced => {
                using var original = new FileStream(displaced, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                // Commit has started. Verify the displaced file even if the caller cancels while replacement is resolving.
                return Hash(original, CancellationToken.None).SequenceEqual(originalHash);
            });
            if (!installed) throw new IOException("The ZIP changed while it was being edited. Reopen it and retry the update.");
        } finally {
            if (temporaryPath.Length != 0) OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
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

/// <summary>ZIP edits keyed by the original entry's zero-based central-directory ordinal.</summary>
public sealed class ZipArchiveEdits {
    internal ZipArchiveEdits(string[] names) => Names = Array.AsReadOnly(names);

    /// <summary>Authored member names in original central-directory order. Directory names end in a separator.</summary>
    public IReadOnlyList<string> Names { get; }
    internal Dictionary<int, (bool Remove, string? NewName, ArchiveWriteEntry? Replacement)> Changes { get; } = new();
    internal List<ArchiveWriteEntry> Additions { get; } = new();

    /// <summary>Appends an authored file or directory after the retained members.</summary>
    public void Add(ArchiveWriteEntry entry) {
        ArgumentNullException.ThrowIfNull(entry);
        Additions.Add(entry);
    }

    /// <summary>Removes the original entry at this ordinal. Removing a directory record leaves its child entries in place.</summary>
    public void Remove(int ordinal) => Set(ordinal, (true, null, null));

    /// <summary>Renames the original entry without recompressing it. Renaming a directory record leaves its child names unchanged.</summary>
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
