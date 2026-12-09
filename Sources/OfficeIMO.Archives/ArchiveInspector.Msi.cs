namespace OfficeIMO.Archives;

public static partial class ArchiveInspector {
    /// <summary>Reads the authored Property table and optionally the summary and CustomAction rows of an MSI.
    /// This operation reads the database as data without opening external media or invoking Windows Installer.</summary>
    public static MsiPackageMetadata ReadMsiMetadata(string packagePath, ArchiveInspectionOptions? options = null,
        bool includeSummary = true, bool includeCustomActions = true, CancellationToken cancellationToken = default) {
        try {
            ArgumentException.ThrowIfNullOrWhiteSpace(packagePath);
            cancellationToken.ThrowIfCancellationRequested();
            using var source = new FileStream(packagePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            return ReadMsiMetadata(source, options, includeSummary, includeCustomActions, cancellationToken);
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }

    /// <summary>Reads inert metadata without decoding CAB payloads. Seekable inputs are read from their beginning
    /// and restored to their original position. Nonseekable inputs are snapshotted from their current position.</summary>
    /// <remarks>The source remains open. Keep seekable input bytes unchanged for the duration of this call.</remarks>
    public static MsiPackageMetadata ReadMsiMetadata(Stream source, ArchiveInspectionOptions? options = null,
        bool includeSummary = true, bool includeCustomActions = true, CancellationToken cancellationToken = default) {
        try {
            ArgumentNullException.ThrowIfNull(source);
            if (!source.CanRead) throw new ArgumentException("Inspection requires a readable stream.", nameof(source));
            ArchiveInspectionOptions requested = options ?? new ArchiveInspectionOptions();
            ArchiveLimits limits = CreateLimits(requested);
            int directoryRecords = Math.Min(65536, requested.MaxDirectoryRecords);
            cancellationToken.ThrowIfCancellationRequested();
            if (!source.CanSeek) {
                using Stream snapshot = ArchiveFormatReader.Snapshot(source, limits, cancellationToken);
                return Read(snapshot);
            }

            long length = source.Length;
            ArchiveLimits.Check(length, limits.Input, nameof(ArchiveInspectionOptions.MaxInputBytes));
            limits.Operation.AdmitInput(length);
            long position = source.Position;
            try { return Read(source); }
            finally { source.Position = position; }

            MsiPackageMetadata Read(Stream input) {
                using var database = new MsiPackageReader(input, limits, cancellationToken, directoryRecords);
                return database.ReadMetadata(includeSummary, includeCustomActions);
            }
        } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
    }
}
