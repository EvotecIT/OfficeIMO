namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Reads the authored Property table and optionally the summary and CustomAction rows of an MSI.
    /// This operation reads the database as data without opening external media or invoking Windows Installer.</summary>
    public static MsiPackageInfo ReadMsiPackageInfo(string path, ArchiveReaderOptions? options = null,
        bool includeSummary = true, bool includeCustomActions = true, CancellationToken cancellationToken = default) {
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            cancellationToken.ThrowIfCancellationRequested();
            using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            return ReadMsiPackageInfo(source, options, includeSummary, includeCustomActions, cancellationToken);
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }

    /// <summary>Reads inert metadata without decoding CAB payloads. Seekable inputs are read from their beginning
    /// and restored to their original position. Nonseekable inputs are snapshotted from their current position.</summary>
    /// <remarks>The stream remains open. Keep seekable input bytes unchanged for the duration of this call.</remarks>
    public static MsiPackageInfo ReadMsiPackageInfo(Stream stream, ArchiveReaderOptions? options = null,
        bool includeSummary = true, bool includeCustomActions = true, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("Inspection requires a readable stream.", nameof(stream));
            ArchiveReaderOptions requested = options ?? new ArchiveReaderOptions();
            ArchiveLimits limits = CreateLimits(requested);
            int directoryRecords = Math.Min(65536, requested.MaxDirectoryRecords);
            cancellationToken.ThrowIfCancellationRequested();
            if (!stream.CanSeek) {
                using Stream snapshot = ArchiveFormatReader.Snapshot(stream, limits, cancellationToken);
                return Read(snapshot);
            }

            long length = stream.Length;
            ArchiveLimits.Check(length, limits.Input, nameof(ArchiveReaderOptions.MaxInputBytes));
            limits.Operation.AdmitInput(length);
            long position = stream.Position;
            try { return Read(stream); }
            finally { stream.Position = position; }

            MsiPackageInfo Read(Stream input) {
                using var database = new MsiPackageReader(input, limits, cancellationToken, directoryRecords);
                return database.ReadPackageInfo(includeSummary, includeCustomActions);
            }
        } catch (InvalidDataException error) { throw ArchiveCorruption.From(error); }
    }
}
