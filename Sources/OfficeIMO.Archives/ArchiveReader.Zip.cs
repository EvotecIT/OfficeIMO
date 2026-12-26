using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives {

    public sealed partial class ArchiveReader {
        private Stream? _zipSource;
        private List<OfficeArchiveSafety.ZipCentralDirectoryRecord>? _zipRecords;
        private long _zipWorkBytes;

        private IReadOnlyList<ArchiveEntry> ReadZipInventory(Stream input, CancellationToken token,
            IReadOnlyList<long>? volumeStarts) {
            _zipSource = input;
            _zipRecords = ZipArchiveContent.ReadDirectory(_zipSource, _limits, token, volumeStarts);
            var entries = new List<ArchiveEntry>(_zipRecords.Count);
            long total = 0;
            foreach (var record in _zipRecords) {
                token.ThrowIfCancellationRequested();
                string name = ArchiveZipNames.Decode(record, _limits.ZipLegacyCodePage);
                if (!_limits.DeferSizeLimitsUntilRead) {
                    _limits.CheckEntry(record.UncompressedSize);
                    ArchiveLimits.Add(ref total, record.UncompressedSize, _limits.Expanded, "MaxExpandedBytes");
                }
                entries.Add(ZipEntry(entries.Count, name, record, _limits));
            }
            return entries.AsReadOnly();
        }

        internal static ArchiveEntry ZipEntry(int ordinal, string name, OfficeArchiveSafety.ZipCentralDirectoryRecord record, ArchiveLimits limits) {
            bool directory = name.EndsWith("/", StringComparison.Ordinal) || name.EndsWith("\\", StringComparison.Ordinal);
            var diagnostic = ZipArchiveContent.Unsupported(record, limits.ZipPassword, out ZipMemberScheme scheme);
            ushort method = diagnostic == null || diagnostic.Code == ZipArchiveContent.PasswordRequired ? scheme.Method : record.CompressionMethod;
            var compression = method switch {
                0 => ArchiveCompression.Stored,
                1 => ArchiveCompression.Shrink,
                >= 2 and <= 5 => ArchiveCompression.Reduce,
                6 => ArchiveCompression.Implode,
                8 => ArchiveCompression.Deflate,
                ZipEncryption.Deflate64 => ArchiveCompression.Deflate64,
                ZipEncryption.BZip2 => ArchiveCompression.BZip2,
                ZipEncryption.Lzma => ArchiveCompression.Lzma,
                ZipEncryption.Zstandard => ArchiveCompression.Zstandard,
                ZipEncryption.Xz => ArchiveCompression.Xz,
                ZipEncryption.Ppmd => ArchiveCompression.Ppmd,
                _ => ArchiveCompression.Unknown
            };
            return new ArchiveEntry(ordinal, name, null, name, record.UncompressedSize,
                null, null, null, compression, record.CompressionMethod, null, null, null, null, null,
                diagnostic, directory, record.CompressedSize, ArchiveTimestamp.ReadZipDos(record.DosDate, record.DosTime),
                kind: ZipArchiveContent.IsSymbolicLink(record) ? ArchiveEntryKind.SymbolicLink : ArchiveEntryKind.File,
                unixMode: ZipArchiveContent.UnixMode(record));
        }

        private Stream OpenZipMember(int ordinal, CancellationToken token, ArchiveMemberRanges? ranges = null) {
            var record = _zipRecords![ordinal];
            ReserveZipRead(record);
            if (ranges != null && !Entries[ordinal].IsDirectory
                && ZipArchiveContent.TryShareStored(_zipSource!, ranges, record, token, out ArraySegment<byte> held))
                return new ArchiveMemberContent(held);
            byte[] bytes = ZipArchiveContent.ReadVerified(_zipSource!, record, _limits, Entries[ordinal].RawName, ref _zipWorkBytes, token);
            if (Entries[ordinal].IsDirectory && bytes.Length != 0) throw ArchiveCorruption.Create("ZIP directory member has content.");
            return new ArchiveMemberContent(bytes);
        }

        private void ReserveZipRead(OfficeArchiveSafety.ZipCentralDirectoryRecord record) {
            _limits.CheckEntry(record.UncompressedSize);
            ArchiveLimits.Check(record.UncompressedSize, _limits.Expanded - _readBytes, "MaxExpandedBytes");
            ZipArchiveContent.Charge(record, _limits, ref _zipWorkBytes);
            ArchiveLimits.Add(ref _readBytes, record.UncompressedSize, _limits.Expanded, "MaxExpandedBytes");
        }

        private void VerifyZipMember(int ordinal, Stream destination, CancellationToken token) {
            var record = _zipRecords![ordinal];
            ReserveZipRead(record);
            if (Entries[ordinal].IsDirectory && record.UncompressedSize != 0) throw ArchiveCorruption.Create("ZIP directory member has content.");
            ZipArchiveContent.CopyVerified(_zipSource!, record, _limits, Entries[ordinal].RawName, destination, ref _zipWorkBytes, token);
        }

        private ArchiveReadBatch ReadZipMembers(IReadOnlyList<int> ordinals, long maximum, CancellationToken token) {
            if (maximum < 0) throw new ArgumentOutOfRangeException("maxSelectedBytes");
            if (ordinals.Count > Entries.Count) throw new ArgumentException("The request exceeds the inventory count.", nameof(ordinals));
            var selected = new int[ordinals.Count];
            var seen = new ArchiveOrdinalCheck(selected);
            long bytes = 0, stored = 0;
            long work = 0;
            for (int index = 0; index < selected.Length; index++) {
                token.ThrowIfCancellationRequested();
                int ordinal = ordinals[index];
                if (ordinal < 0 || ordinal >= Entries.Count) throw new ArgumentOutOfRangeException(nameof(ordinals));
                if (!seen.Add(ordinal)) throw new ArgumentException("A source ordinal is repeated.", nameof(ordinals));
                var entry = Entries[ordinal];
                if (entry.Diagnostic != null && entry.Diagnostic.Code != ZipArchiveContent.PasswordRequired) throw new NotSupportedException(entry.Diagnostic.Code + ": " + entry.Diagnostic.Message);
                _limits.CheckEntry(entry.Length);
                ArchiveLimits.Add(ref bytes, entry.Length, maximum, "maxSelectedBytes");
                ArchiveLimits.Add(ref work, ZipArchiveContent.Work(_zipRecords![ordinal]), long.MaxValue, "Operation.MaxDecompressionWorkBytes");
                if (_zipRecords[ordinal].CompressionMethod == 0) stored += entry.Length;
            }
            ArchiveLimits.Check(bytes, _limits.Expanded - _readBytes, "MaxExpandedBytes");
            ArchiveLimits.Check(work, _limits.DecompressionWork.MaxBytes - _zipWorkBytes,
                nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
            _limits.Operation.CheckRead(bytes, bytes, work);
            long before = _readBytes;
            long workBefore = _zipWorkBytes;
            ArchiveMemberRanges? ranges = ArchiveMemberRanges.For(_zipSource!, stored);
            var members = new List<ArchiveReadMember>(selected.Length);
            try {
                foreach (int ordinal in selected) {
                    token.ThrowIfCancellationRequested();
                    members.Add(new ArchiveReadMember(Entries[ordinal], OpenZipMember(ordinal, token, ranges)));
                }
                token.ThrowIfCancellationRequested();
                return new ArchiveReadBatch(members, bytes, _readBytes - before, _zipWorkBytes - workBefore);
            } catch { foreach (var member in members) member.Content.Dispose(); throw; }
        }

    }
}
