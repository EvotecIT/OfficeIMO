using OfficeIMO.Core.Internal.Cabinet;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives {

    public sealed partial class ArchiveInspection {
        /// <summary>Copies one complete verified member to a writable caller-owned stream at its current position.
        /// Members spool to a private temporary file and are fully verified before the destination receives bytes.
        /// MaxTemporaryBytes covers that file and any BCJ2 intermediate files. CAB, MSI and 7z verify the complete
        /// containing folder. Integrity failures leave the destination untouched.
        /// Cancellation or I/O failure during the final copy can leave a verified prefix; the caller owns output rollback.
        /// The destination is left open. This operation does not make input snapshots lazy or bound process peak memory.</summary>
        public void CopyTo(int ordinal, Stream destination, CancellationToken cancellationToken = default) {
            try {
                ArgumentNullException.ThrowIfNull(destination);
                if (!destination.CanWrite) throw new ArgumentException("A writable destination is required.", nameof(destination));
                lock (_gate) {
                    ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                    ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
                    ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Entries.Count);
                    var entry = Entries[ordinal];
                    ThrowIfRarLegacyStructureInvalid(entry);
                    ThrowIfRar5StructureInvalid(entry);
                    // The verified read classifies the missing credential after checking the stored pack where applicable.
                    if (entry.Diagnostic != null && entry.Diagnostic.Code is not
                        (ZipArchiveContent.PasswordRequired or SevenZipAes.PasswordRequired or Rar5EncryptionRecord.PasswordRequired))
                        throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                    if (_sevenZip != null || _rarLegacy != null) _limits.CheckEntry(entry.Length);
                    long temporaryBytes = entry.Length;
                    long folderTemporary = entry.FolderOrdinal is int folder ? _sevenZip?.Folder(folder).TemporaryBytes ?? 0 : 0;
                    ArchiveLimits.Add(ref temporaryBytes, folderTemporary, _limits.TemporaryBytes,
                        nameof(ArchiveInspectionOptions.MaxTemporaryBytes));
                    using var spool = ArchiveTemporaryFile.Create();
                    CopyMemberToPrivateSink(entry, entry.Length, spool, cancellationToken);
                    if (spool.Length != entry.Length) throw new ArchiveCorruptionException("Member length differs from its declared complete size.");
                    spool.Position = 0;
                    Copy(spool, destination, cancellationToken);
                }
            } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
        }

        // A grouped format verifies the full containing block through a single representative member.
        // selectedBytes counts all members requested from that block; only the representative's bytes reach the sink.
        private void CopyMemberToPrivateSink(ArchiveEntry entry, long selectedBytes, Stream sink, CancellationToken token) {
            if (Kind == ArchiveFormatKind.Zip) VerifyZipMember(entry.Ordinal, sink, token);
            else if (_tar != null) CopyTarMember(entry.Ordinal, sink, token);
            else if (_package != null) CopyPackageMember(entry.Ordinal, sink, token);
            else if (_rar5 != null) CopyRar5Member(entry, sink, token);
            else if (_rarLegacy != null) CopyRarLegacyMember(entry.Ordinal, sink, token);
            else if (_sevenZip != null) CopySevenZipMember(entry, selectedBytes, sink, token);
            else {
                var cabinet = ReserveCabinetRead(entry, out long remaining, selectedBytes);
                try {
                    cabinet.CopyMemberTo(entry.CabinetOrdinal!.Value, sink, remaining,
                        _limits.DecompressionWork, token);
                } catch (OfficeCabinetException error) {
                    throw _limits.Translate(error, remaining, directoryMaximum: _directoryRecords);
                }
            }
        }

        private static void Copy(Stream source, Stream destination, CancellationToken token) {
            var buffer = new byte[65536];
            while (true) {
                token.ThrowIfCancellationRequested();
                int read = source.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                destination.Write(buffer, 0, read);
            }
        }
    }
}
