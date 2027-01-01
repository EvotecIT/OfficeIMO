using System.IO.Compression;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    internal sealed partial class OpenXmlPackagePartBufferReader {
        /// <summary>The ZIP facts part reads need about one entry.</summary>
        private sealed class PartEntry {
            internal PartEntry(string fullName, long length, long compressedLength, ZipArchiveEntry? archived,
                OfficeArchiveSafety.ZipCentralDirectoryRecord? scanned = null) {
                FullName = fullName;
                Length = length;
                CompressedLength = compressedLength;
                Archived = archived;
                Scanned = scanned;
            }

            internal string FullName { get; }
            internal long Length { get; }
            internal long CompressedLength { get; }
            /// <summary>The entry of this reader's own archive; null when the directory scan supplied the index.</summary>
            internal ZipArchiveEntry? Archived { get; }
            /// <summary>The scanned directory record; null when ZipArchive supplied the index.</summary>
            internal OfficeArchiveSafety.ZipCentralDirectoryRecord? Scanned { get; }
        }

        /// <summary>
        /// Indexes the package from its scanned central directory. ZipArchive converts the time stamp of every entry
        /// through the local time zone, whose rules load on first use, and part reads need none of it. Directories
        /// with anything the scan does not prove, or names whose meaning depends on the platform, keep ZipArchive.
        /// </summary>
        private Dictionary<string, PartEntry>? TryIndexScannedDirectory(bool ignoreWhitespaceNames) {
            // .NET 11 adds CRC checks to ZIP entry streams; retain that authoritative reader.
            if (Environment.Version.Major >= 11 || !_stream.CanSeek) return null;
            _archiveEntryCount = int.MaxValue;
            LoadZipCoordinates(CancellationToken.None);
            List<OfficeArchiveSafety.ZipCentralDirectoryRecord>? records = _zipCoordinates;
            if (records == null) return null;
            foreach (OfficeArchiveSafety.ZipCentralDirectoryRecord record in records) {
                if (!OfficeArchiveSafety.HasSupportedZipFlags(record.SupportFlags, record.CompressionMethod)) return null;
                foreach (byte character in record.NameBytes) {
                    if (character is < 0x20 or > 0x7E or (byte)'\\' or (byte)':') return null;
                }
            }

            _archiveEntryCount = records.Count;
            var entries = new Dictionary<string, PartEntry>(records.Count, StringComparer.OrdinalIgnoreCase);
            foreach (OfficeArchiveSafety.ZipCentralDirectoryRecord record in records) {
                string fullName = Encoding.ASCII.GetString(record.NameBytes);
                AddEntry(entries, new PartEntry(fullName, record.UncompressedSize, record.CompressedSize, archived: null, record),
                    isDirectory: fullName.Length == 0 || fullName[fullName.Length - 1] == '/', ignoreWhitespaceNames);
            }
            return entries;
        }

        private static Dictionary<string, PartEntry> IndexArchive(ZipArchive archive, bool ignoreWhitespaceNames) {
            var entries = new Dictionary<string, PartEntry>(StringComparer.OrdinalIgnoreCase);
            foreach (ZipArchiveEntry entry in archive.Entries) {
                AddEntry(entries, new PartEntry(entry.FullName, entry.Length, entry.CompressedLength, entry),
                    isDirectory: string.IsNullOrEmpty(entry.Name), ignoreWhitespaceNames);
            }
            return entries;
        }

        private static void AddEntry(Dictionary<string, PartEntry> entries, PartEntry entry, bool isDirectory, bool ignoreWhitespaceNames) {
            if (isDirectory || (ignoreWhitespaceNames && string.IsNullOrWhiteSpace(entry.FullName))) return;
            string normalized = NormalizePartName(entry.FullName.Replace('\\', '/'));
            if (entries.ContainsKey(normalized)) {
                throw new OpenXmlPackagePartIndexException(
                    $"The Open XML package contains ambiguous part name '{FormatPartNameForDisplay(normalized)}'.");
            }

            entries.Add(normalized, entry);
        }

        /// <summary>
        /// Ends at the declared length, as the entry streams of ZipArchive do. It wraps the inflating stream because
        /// DeflateStream routes some reads of a derived class back through its other overrides.
        /// </summary>
        private sealed class DeclaredLengthInflateStream : Stream {
            private readonly DeflateStream _inflate;
            private long _remaining;

            internal DeclaredLengthInflateStream(Stream compressed, long length) {
                _inflate = new DeflateStream(compressed, CompressionMode.Decompress);
                _remaining = length;
            }

            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

            public override int Read(byte[] buffer, int offset, int count) {
                int read = _inflate.Read(buffer, offset, (int)Math.Min(count, _remaining));
                _remaining -= read;
                return read;
            }

            public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
                int read = await _inflate.ReadAsync(buffer, offset, (int)Math.Min(count, _remaining), cancellationToken).ConfigureAwait(false);
                _remaining -= read;
                return read;
            }

#if NET8_0_OR_GREATER
            public override int Read(Span<byte> buffer) {
                int read = _inflate.Read(buffer.Length > _remaining ? buffer.Slice(0, (int)_remaining) : buffer);
                _remaining -= read;
                return read;
            }

            public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) {
                int read = await _inflate.ReadAsync(buffer.Length > _remaining ? buffer.Slice(0, (int)_remaining) : buffer, cancellationToken).ConfigureAwait(false);
                _remaining -= read;
                return read;
            }
#endif

            public override int ReadByte() {
                if (_remaining == 0) return -1;
                int value = _inflate.ReadByte();
                if (value >= 0) _remaining--;
                return value;
            }

            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

            protected override void Dispose(bool disposing) {
                if (disposing) _inflate.Dispose();
                base.Dispose(disposing);
            }
        }
    }
}
