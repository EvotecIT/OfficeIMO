namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    /// <summary>Returns whether the payload starts like a classic TIFF or a BigTIFF file.</summary>
    internal static bool IsTiffOrBigTiff(byte[]? encodedBytes) =>
        IsTiff(encodedBytes) || encodedBytes != null && encodedBytes.Length >= 4 &&
        (encodedBytes[0] == (byte)'I' && encodedBytes[1] == (byte)'I' && encodedBytes[2] == 43 && encodedBytes[3] == 0 ||
         encodedBytes[0] == (byte)'M' && encodedBytes[1] == (byte)'M' && encodedBytes[2] == 0 && encodedBytes[3] == 43);

    /// <summary>
    /// Reads image directories in both file layouts. Classic TIFF has 32-bit offsets and 12-byte entries; BigTIFF has 64-bit offsets
    /// and 20-byte entries. The complete file is in memory, so every valid offset fits <see cref="int"/>.
    /// </summary>
    private readonly struct TiffLayout {
        private readonly byte[] _data;

        internal TiffLayout(byte[] data) {
            _data = data;
            LittleEndian = data[0] == (byte)'I';
            IsBig = ReadUInt16(data, 2, LittleEndian) == 43;
            if (!IsBig) return;
            if (ReadUInt16(data, 4, LittleEndian) != 8 || ReadUInt16(data, 6, LittleEndian) != 0) {
                throw new FormatException("The BigTIFF header is not supported.");
            }
        }

        internal bool LittleEndian { get; }
        internal bool IsBig { get; }
        internal int FirstDirectory => ReadPointer(IsBig ? 8 : 4);
        private int CountSize => IsBig ? 8 : 2;
        private int EntrySize => IsBig ? 20 : 12;
        private int PointerSize => IsBig ? 8 : 4;

        /// <summary>Checks that a whole directory lies inside the file and returns its entry count and the next page.</summary>
        internal bool TryMeasureDirectory(int offset, out int entryCount, out int nextDirectory, bool allowEmpty = false, bool pagesOnly = true) {
            entryCount = nextDirectory = 0;
            if (offset < 8 || !HasBytes(_data, offset, CountSize)) return false;
            ulong count = IsBig ? ReadUInt64(_data, offset, LittleEndian) : (ulong)ReadUInt16(_data, offset, LittleEndian);
            if (count == 0 && !allowEmpty || count > (ulong)_data.Length / (uint)EntrySize) return false;
            entryCount = (int)count;
            int table = checked(entryCount * EntrySize);
            if (!HasBytes(_data, offset + CountSize, checked(table + PointerSize))) return false;
            nextDirectory = ReadPointer(offset + CountSize + table);
            if (pagesOnly && IsCredentialAtEnd(nextDirectory)) nextDirectory = 0;
            return true;
        }

        /// <summary>
        /// In a file with several pages, Content Credentials (C2PA) are the only entry of a directory behind the last page. That
        /// directory is no page.
        /// </summary>
        private bool IsCredentialAtEnd(int offset) =>
            offset >= 8 && HasBytes(_data, offset, CountSize + EntrySize + PointerSize) &&
            (IsBig ? ReadUInt64(_data, offset, LittleEndian) : (ulong)ReadUInt16(_data, offset, LittleEndian)) == 1 &&
            ReadUInt16(_data, offset + CountSize, LittleEndian) == OfficeIMO.Provenance.OfficeProvenanceTiff.C2paTag &&
            ReadPointer(offset + CountSize + EntrySize) == 0;

        /// <summary>Reads the entries of a directory and locates their values, which short values keep inside the entry.</summary>
        internal bool TryReadDirectory(int offset, CancellationToken cancellationToken, out Dictionary<int, TiffEntry> entries, out int nextDirectory, bool allowEmpty = false, bool pagesOnly = true) {
            entries = new Dictionary<int, TiffEntry>();
            if (!TryMeasureDirectory(offset, out int entryCount, out nextDirectory, allowEmpty, pagesOnly)) return false;
            int entry = offset + CountSize;
            for (int index = 0; index < entryCount; index++, entry += EntrySize) {
                if ((index & 0xFF) == 0) cancellationToken.ThrowIfCancellationRequested();
                int tag = ReadUInt16(_data, entry, LittleEndian);
                int type = ReadUInt16(_data, entry + 2, LittleEndian);
                ulong count = IsBig ? ReadUInt64(_data, entry + 4, LittleEndian) : ReadUInt32(_data, entry + 4, LittleEndian);
                int itemSize = OfficeTiffStructureValidator.GetTypeSize((ushort)type, IsBig);
                if (itemSize == 0 || count == 0 || count > int.MaxValue || entries.ContainsKey(tag)) return false;
                int valueField = entry + 4 + PointerSize;
                long byteCount = (long)count * itemSize;
                int valueOffset = byteCount <= PointerSize ? valueField : ReadPointer(valueField);
                if (byteCount > int.MaxValue || !HasBytes(_data, valueOffset, (int)byteCount)) return false;
                entries.Add(tag, new TiffEntry(type, (int)count, valueOffset));
            }
            return true;
        }

        private int ReadPointer(int offset) {
            if (!IsBig) return ReadOffset(_data, offset, LittleEndian);
            ulong value = ReadUInt64(_data, offset, LittleEndian);
            if (value > int.MaxValue) throw new FormatException("TIFF offset exceeds supported integer bounds.");
            return (int)value;
        }
    }

    private static ulong ReadUInt64(byte[] data, int offset, bool littleEndian) {
        ulong first = ReadUInt32(data, offset, littleEndian), second = ReadUInt32(data, offset + 4, littleEndian);
        return littleEndian ? second << 32 | first : first << 32 | second;
    }

    private readonly struct TiffEntry {
        internal TiffEntry(int type, int count, int valueOffset) {
            Type = type;
            Count = count;
            ValueOffset = valueOffset;
        }

        internal int Type { get; }
        internal int Count { get; }

        /// <summary>Position of the first value, whether it is stored in the entry or elsewhere in the file.</summary>
        internal int ValueOffset { get; }
    }
}
