using OfficeIMO.Core.Internal.Cabinet;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Archives.SevenZip;

namespace OfficeIMO.Archives {

    public sealed partial class ArchiveReader {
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
                    using Stream spool = SpoolMember(entry, cancellationToken);
                    Copy(spool, destination, cancellationToken);
                }
            } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
        }

        /// <summary>Copies one complete verified member to a caller-owned stream, writing it asynchronously. The member is
        /// decoded and verified into a private temporary file on the calling thread first, exactly as
        /// <see cref="CopyTo(int, Stream, CancellationToken)"/> does; only the final copy to the destination is asynchronous.</summary>
        /// <inheritdoc cref="CopyTo(int, Stream, CancellationToken)"/>
        public async Task CopyToAsync(int ordinal, Stream destination, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("A writable destination is required.", nameof(destination));
            Stream spool;
            try {
                lock (_gate) {
                    ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                    ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
                    ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Entries.Count);
                    var entry = Entries[ordinal];
                    ThrowIfRarLegacyStructureInvalid(entry);
                    ThrowIfRar5StructureInvalid(entry);
                    if (entry.Diagnostic != null && entry.Diagnostic.Code is not
                        (ZipArchiveContent.PasswordRequired or SevenZipAes.PasswordRequired or Rar5EncryptionRecord.PasswordRequired))
                        throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                    spool = SpoolMember(entry, cancellationToken);
                }
            } catch (InvalidDataException error) { throw ArchiveCorruptionException.From(error); }
            using (spool) await spool.CopyToAsync(destination, 81920, cancellationToken).ConfigureAwait(false);
        }

        private long SpoolFolderTemporaryBytes(ArchiveEntry entry) =>
            entry.FolderOrdinal is int folder ? _sevenZip?.Folder(folder).TemporaryBytes ?? 0 : 0;

        /// <summary>Decodes and verifies one member into a private temporary file charged to MaxTemporaryBytes and returns
        /// it positioned at the start. The caller disposes it, which deletes the file.</summary>
        private Stream SpoolMember(ArchiveEntry entry, CancellationToken token, bool reserved = false) {
            if (_sevenZip != null || _rarLegacy != null) _limits.CheckEntry(entry.Length);
            long temporaryBytes = entry.Length;
            ArchiveLimits.Add(ref temporaryBytes, SpoolFolderTemporaryBytes(entry), _limits.TemporaryBytes,
                nameof(ArchiveReaderOptions.MaxTemporaryBytes));
            Stream spool = ArchiveTemporaryFile.Create();
            try {
                CopyMemberToPrivateSink(entry, entry.Length, spool, token, reserved);
                if (spool.Length != entry.Length) throw new ArchiveCorruptionException("Member length differs from its declared complete size.");
                spool.Position = 0;
                return spool;
            } catch { spool.Dispose(); throw; }
        }

        // A grouped format verifies the full containing block through a single representative member.
        // selectedBytes counts all members requested from that block; only the representative's bytes reach the sink.
        private void CopyMemberToPrivateSink(ArchiveEntry entry, long selectedBytes, Stream sink, CancellationToken token,
            bool reserved = false) {
            if (Kind == ArchiveFormatKind.Zip) VerifyZipMember(entry.Ordinal, sink, token);
            else if (_tar != null) CopyTarMember(entry.Ordinal, sink, token, reserved);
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
