using System.IO.Compression;
using System.Text;
using System.Xml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    /// <summary>Rewrites a ZIP package with selected entries changed and every other entry copied byte for byte.</summary>
    internal sealed class ExcelPackageEntrySplicer {
        private const uint LocalHeaderSignature = 0x04034B50;
        private const uint CentralHeaderSignature = 0x02014B50;
        private const uint EndOfCentralDirectorySignature = 0x06054B50;
        private const int LocalHeaderSize = 30;
        private const int CentralHeaderSize = 46;
        private const int EndRecordSize = 22;

        private readonly byte[] _package;
        private readonly int _endRecord;
        private readonly int _directoryOffset;
        private readonly Dictionary<string, Entry> _entries = new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, Replacement> _replacements = new Dictionary<string, Replacement>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _removals = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private ExcelPackageEntrySplicer(byte[] package, int endRecord, int directoryOffset) {
            _package = package;
            _endRecord = endRecord;
            _directoryOffset = directoryOffset;
        }

        internal IEnumerable<string> Names => _entries.Keys;

        /// <summary>
        /// Returns the package after <paramref name="edit"/>, or null when it is outside the plain ZIP shape handled
        /// here, when <paramref name="edit"/> rejects it with <see cref="InvalidDataException"/>, or when nothing changed.
        /// </summary>
        internal static byte[]? TryEdit(byte[] package, Action<ExcelPackageEntrySplicer> edit) {
            try {
                ExcelPackageEntrySplicer? splicer = Open(package);
                if (splicer == null) return null;
                edit(splicer);
                return splicer.Build();
            } catch (Exception exception) when (exception is InvalidDataException or XmlException or ArgumentException or InvalidOperationException or IndexOutOfRangeException or OverflowException) {
                return null;
            }
        }

        /// <summary>Returns the size of all entries once expanded, or null outside the plain ZIP shape handled here.</summary>
        internal static long? MeasureExpandedSize(byte[] package) {
            ExcelPackageEntrySplicer? splicer = Open(package);
            if (splicer == null) return null;
            long total = 0;
            foreach (Entry entry in splicer._entries.Values) total += ReadUInt32(package, entry.CentralOffset + 24);
            return total;
        }

        internal bool Contains(string name) => _entries.ContainsKey(name);

        internal bool Matches(string name, byte[] content, int length) {
            Entry entry = _entries[name];
            return ReadUInt32(_package, entry.CentralOffset + 24) == length
                && ReadUInt32(_package, entry.CentralOffset + 16) == Crc(content, length);
        }

        internal void Replace(string name, byte[] content) => Replace(name, content, content.Length);

        /// <summary>Compresses the first <paramref name="length"/> bytes as the entry's new content; the caller keeps the array.</summary>
        internal void Replace(string name, byte[] content, int length) {
            if (!_entries.ContainsKey(name)) throw new InvalidDataException($"Package entry '{name}' is missing.");
            _replacements[name] = new Replacement(Deflate(content, length), length, (uint)Crc(content, length));
        }

        /// <summary>Returns the package with <paramref name="name"/> replaced by <paramref name="content"/>.</summary>
        internal byte[] BuildWith(string name, byte[] content) {
            Replace(name, content);
            return Build()!;
        }

        internal void Remove(string name) {
            if (!_entries.ContainsKey(name)) throw new InvalidDataException($"Package entry '{name}' is missing.");
            _removals.Add(name);
        }

        internal byte[] Read(string name) {
            if (!_entries.TryGetValue(name, out Entry? entry)) throw new InvalidDataException($"Package entry '{name}' is missing.");
            if (ReadUInt32(_package, entry.LocalOffset) != LocalHeaderSignature) throw new InvalidDataException("Invalid local header.");
            int data = entry.LocalOffset + LocalHeaderSize + ReadUInt16(_package, entry.LocalOffset + 26) + ReadUInt16(_package, entry.LocalOffset + 28);
            int method = ReadUInt16(_package, entry.CentralOffset + 10);
            int compressedSize = checked((int)ReadUInt32(_package, entry.CentralOffset + 20));
            var content = new byte[checked((int)ReadUInt32(_package, entry.CentralOffset + 24))];
            if (method == 0) {
                Buffer.BlockCopy(_package, data, content, 0, content.Length);
                return content;
            }
            if (method != 8) throw new InvalidDataException("Unsupported compression.");
            using var compressed = new MemoryStream(_package, data, compressedSize, writable: false);
            using var deflate = new DeflateStream(compressed, CompressionMode.Decompress);
            int read = 0;
            while (read < content.Length) {
                int block = deflate.Read(content, read, content.Length - read);
                if (block == 0) throw new InvalidDataException("Truncated package entry.");
                read += block;
            }
            return content;
        }

        /// <summary>
        /// Opens only archives every ZIP reader agrees on: one disk, no ZIP64 records, a central directory that ends
        /// at the end record, unencrypted entries and ASCII names that differ by more than letter case. Anything else
        /// returns null so callers keep their archive route and its errors.
        /// </summary>
        internal static ExcelPackageEntrySplicer? TryOpenPlain(byte[] package) {
            ExcelPackageEntrySplicer? splicer;
            try {
                splicer = Open(package);
            } catch (Exception exception) when (exception is ArgumentException or IndexOutOfRangeException) {
                return null;
            }
            if (splicer == null) return null;

            int end = splicer._endRecord;
            if (ReadUInt16(package, end + 6) != 0
                || ReadUInt16(package, end + 8) != ReadUInt16(package, end + 10)
                || splicer._directoryOffset + ReadUInt32(package, end + 12) != end
                || (end >= 20 && ReadUInt32(package, end - 20) == 0x07064B50)) {
                return null;
            }

            int directoryEnd = splicer._directoryOffset;
            foreach (Entry entry in splicer._entries.Values) {
                directoryEnd = Math.Max(directoryEnd, entry.CentralOffset + entry.CentralLength);
                if ((ReadUInt16(package, entry.CentralOffset + 8) & 0x0001) != 0) return null;
                foreach (char character in entry.Name) {
                    if (character < 0x20 || character > 0x7E) return null;
                }
            }
            return directoryEnd == end ? splicer : null;
        }

        /// <summary>Whether an entry has exactly this name, as a ZIP reader's lookup would find it.</summary>
        internal bool ContainsExact(string name) =>
            _entries.TryGetValue(name, out Entry? entry) && string.Equals(entry.Name, name, StringComparison.Ordinal);

        /// <summary>
        /// Reads an entry whose name matches exactly, or returns null when it is missing. Throws
        /// <see cref="InvalidDataException"/> when the stored data does not match its size and CRC.
        /// </summary>
        internal byte[]? ReadExact(string name) {
            if (!_entries.TryGetValue(name, out Entry? entry) || !string.Equals(entry.Name, name, StringComparison.Ordinal)) return null;
            int method = ReadUInt16(_package, entry.CentralOffset + 10);
            if (method == 0 && ReadUInt32(_package, entry.CentralOffset + 20) != ReadUInt32(_package, entry.CentralOffset + 24)) {
                throw new InvalidDataException("Stored entry sizes differ.");
            }
            byte[] content = Read(name);
            if (ReadUInt32(_package, entry.CentralOffset + 16) != Crc(content, content.Length)) {
                throw new InvalidDataException("Entry CRC does not match.");
            }
            return content;
        }

        private static ExcelPackageEntrySplicer? Open(byte[] package) {
            int end = FindEndRecord(package);
            if (end < 0) return null;
            int count = ReadUInt16(package, end + 10);
            long directoryOffset = ReadUInt32(package, end + 16);
            if (count == 0xFFFF || directoryOffset == 0xFFFFFFFFL || ReadUInt16(package, end + 4) != 0) return null;

            var splicer = new ExcelPackageEntrySplicer(package, end, (int)directoryOffset);
            int cursor = (int)directoryOffset;
            for (int index = 0; index < count; index++) {
                if (ReadUInt32(package, cursor) != CentralHeaderSignature) return null;
                int nameLength = ReadUInt16(package, cursor + 28);
                int headerLength = CentralHeaderSize + nameLength + ReadUInt16(package, cursor + 30) + ReadUInt16(package, cursor + 32);
                long localOffset = ReadUInt32(package, cursor + 42);
                if (localOffset == 0xFFFFFFFFL) return null;
                string name = Encoding.UTF8.GetString(package, cursor + CentralHeaderSize, nameLength);
                splicer._entries.Add(name, new Entry(name, cursor, headerLength, (int)localOffset));
                cursor += headerLength;
            }
            return splicer;
        }

        private byte[]? Build() {
            if (_replacements.Count == 0 && _removals.Count == 0) return null;
            Entry[] ordered = _entries.Values.OrderBy(static entry => entry.LocalOffset).ToArray();
            for (int index = 0; index < ordered.Length; index++) {
                ordered[index].LocalEnd = index + 1 < ordered.Length ? ordered[index + 1].LocalOffset : _directoryOffset;
            }

            // Sizing the package first means it is built once, in the array the document keeps as its next baseline.
            int endLength = _package.Length - _endRecord;
            int directoryLength = 0;
            int kept = 0;
            long size = endLength;
            foreach (KeyValuePair<string, Entry> pair in _entries) {
                if (_removals.Contains(pair.Key)) continue;
                Entry entry = pair.Value;
                kept++;
                directoryLength += entry.CentralLength;
                size += entry.CentralLength;
                if (_replacements.TryGetValue(pair.Key, out Replacement replacement)) {
                    size += LocalHeaderSize + ReadUInt16(_package, entry.CentralOffset + 28) + replacement.Compressed.Length;
                } else {
                    size += entry.LocalEnd - entry.LocalOffset;
                }
            }

            var output = new byte[checked((int)size)];
            int directoryStart = output.Length - endLength - directoryLength;
            int position = 0;
            int central = directoryStart;
            foreach (Entry entry in ordered) {
                bool removed = _removals.Contains(entry.Name);
                if (!removed && _replacements.TryGetValue(entry.Name, out Replacement replacement)) {
                    position = WriteReplacement(entry, replacement, output, position, central);
                } else if (!removed) {
                    int length = entry.LocalEnd - entry.LocalOffset;
                    Buffer.BlockCopy(_package, entry.LocalOffset, output, position, length);
                    Buffer.BlockCopy(_package, entry.CentralOffset, output, central, entry.CentralLength);
                    WriteUInt32(output, central + 42, (uint)position);
                    position += length;
                } else {
                    continue;
                }
                central += entry.CentralLength;
            }

            int end = directoryStart + directoryLength;
            Buffer.BlockCopy(_package, _endRecord, output, end, endLength);
            WriteUInt16(output, end + 8, (ushort)kept);
            WriteUInt16(output, end + 10, (ushort)kept);
            WriteUInt32(output, end + 12, (uint)directoryLength);
            WriteUInt32(output, end + 16, (uint)directoryStart);
            return output;
        }

        private static MemoryStream Deflate(byte[] content, int length) {
            var deflated = new MemoryStream(length / 4 + 64);
            using (var deflate = new DeflateStream(deflated, CompressionLevel.Fastest, leaveOpen: true)) {
                deflate.Write(content, 0, length);
            }
            return deflated;
        }

        private int WriteReplacement(Entry entry, in Replacement content, byte[] output, int position, int central) {
            int nameLength = ReadUInt16(_package, entry.CentralOffset + 28);
            int compressedLength = (int)content.Compressed.Length;
            WriteUInt32(output, position, LocalHeaderSignature);
            Buffer.BlockCopy(_package, entry.CentralOffset + 6, output, position + 4, 2);
            WriteUInt16(output, position + 6, (ushort)(ReadUInt16(_package, entry.CentralOffset + 8) & ~0x0008));
            WriteUInt16(output, position + 8, 8);
            Buffer.BlockCopy(_package, entry.CentralOffset + 12, output, position + 10, 4);
            WriteUInt32(output, position + 14, content.Crc);
            WriteUInt32(output, position + 18, (uint)compressedLength);
            WriteUInt32(output, position + 22, (uint)content.Length);
            WriteUInt16(output, position + 26, (ushort)nameLength);
            Buffer.BlockCopy(_package, entry.CentralOffset + CentralHeaderSize, output, position + LocalHeaderSize, nameLength);
            Buffer.BlockCopy(content.Compressed.GetBuffer(), 0, output, position + LocalHeaderSize + nameLength, compressedLength);

            Buffer.BlockCopy(_package, entry.CentralOffset, output, central, entry.CentralLength);
            WriteUInt16(output, central + 8, (ushort)(ReadUInt16(output, central + 8) & ~0x0008));
            WriteUInt16(output, central + 10, 8);
            WriteUInt32(output, central + 16, content.Crc);
            WriteUInt32(output, central + 20, (uint)compressedLength);
            WriteUInt32(output, central + 24, (uint)content.Length);
            WriteUInt32(output, central + 42, (uint)position);
            return position + LocalHeaderSize + nameLength + compressedLength;
        }

        private static long Crc(byte[] content, int length) =>
            OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), content, 0, length));

        private static int FindEndRecord(byte[] package) {
            int lowest = Math.Max(0, package.Length - EndRecordSize - ushort.MaxValue);
            for (int index = package.Length - EndRecordSize; index >= lowest; index--) {
                if (ReadUInt32(package, index) == EndOfCentralDirectorySignature
                    && index + EndRecordSize + ReadUInt16(package, index + 20) == package.Length) {
                    return index;
                }
            }
            return -1;
        }

        private static int ReadUInt16(byte[] data, int offset) => data[offset] | data[offset + 1] << 8;

        private static long ReadUInt32(byte[] data, int offset) =>
            (uint)(data[offset] | data[offset + 1] << 8 | data[offset + 2] << 16 | data[offset + 3] << 24);

        private static void WriteUInt16(byte[] data, int offset, ushort value) {
            data[offset] = (byte)value;
            data[offset + 1] = (byte)(value >> 8);
        }

        private static void WriteUInt32(byte[] data, int offset, uint value) {
            WriteUInt16(data, offset, (ushort)value);
            WriteUInt16(data, offset + 2, (ushort)(value >> 16));
        }

        private readonly struct Replacement {
            internal Replacement(MemoryStream compressed, int length, uint crc) {
                Compressed = compressed;
                Length = length;
                Crc = crc;
            }

            internal MemoryStream Compressed { get; }
            internal int Length { get; }
            internal uint Crc { get; }
        }

        private sealed class Entry {
            internal Entry(string name, int centralOffset, int centralLength, int localOffset) {
                Name = name;
                CentralOffset = centralOffset;
                CentralLength = centralLength;
                LocalOffset = localOffset;
            }

            internal string Name { get; }
            internal int CentralOffset { get; }
            internal int CentralLength { get; }
            internal int LocalOffset { get; }
            internal int LocalEnd { get; set; }
        }
    }
}
