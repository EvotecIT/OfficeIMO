using OfficeIMO.Core.Internal.Cabinet;

namespace OfficeIMO.Archives {

    public sealed partial class ArchiveInspection {
        /// <summary>Copies one complete verified member to a writable caller-owned stream at its current position.
        /// Members spool to a private temporary file under MaxTemporaryBytes and are fully verified before the destination
        /// receives bytes. CAB/MSI verify the complete containing folder. Integrity failures leave the destination untouched.
        /// Cancellation or I/O failure during the final copy can leave a verified prefix; the caller owns output rollback.
        /// The destination is left open. This operation does not make input snapshots lazy or bound process peak memory.</summary>
        public void CopyTo(int ordinal, Stream destination, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("A writable destination is required.", nameof(destination));
            lock (_gate) {
                ThrowIfDisposed(); cancellationToken.ThrowIfCancellationRequested();
                ArgumentOutOfRangeException.ThrowIfNegative(ordinal);
                ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(ordinal, Entries.Count);
                var entry = Entries[ordinal];
                // A missing password is reported by the ZIP read itself as ArchivePasswordException, as OpenRead does.
                if (entry.Diagnostic != null && entry.Diagnostic.Code != ZipArchiveContent.PasswordRequired)
                    throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                ArchiveLimits.Check(entry.Length, _limits.TemporaryBytes, nameof(ArchiveInspectionOptions.MaxTemporaryBytes));
                using var spool = ArchiveTemporaryFile.Create();
                if (Format == ArchiveFormat.Zip) VerifyZipMember(ordinal, spool, cancellationToken);
                else if (_tar != null) CopyTarMember(ordinal, spool, cancellationToken);
                else if (_sevenZip != null || _rar5 != null) {
                    using Stream member = OpenRead(ordinal, cancellationToken);
                    Copy(member, spool, cancellationToken);
                } else {
                    var cabinet = ReserveCabinetRead(entry, out long remaining);
                    try {
                        cabinet.CopyMemberTo(entry.CabinetOrdinal!.Value, spool, remaining,
                            _limits.DecompressionWork, cancellationToken);
                    } catch (OfficeCabinetException error) {
                        throw _limits.Translate(error, remaining, directoryMaximum: _directoryRecords);
                    }
                }
                if (spool.Length != entry.Length) throw new InvalidDataException("Member length differs from its declared complete size.");
                spool.Position = 0;
                Copy(spool, destination, cancellationToken);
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
