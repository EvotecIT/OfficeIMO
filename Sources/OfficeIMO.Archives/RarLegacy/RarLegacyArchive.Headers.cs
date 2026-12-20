using System.Text;
using OfficeIMO.Archives.Rar5;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    private const byte MainHeader = 0x73;
    private const byte FileHeader = 0x74;
    private const byte EndHeader = 0x7b;
    private const int HeaderPrefixSize = 7;
    private const int SplitBefore = 1;
    private const int SplitAfter = 2;
    private const int SolidFile = 0x10;
    private const int VolumeFlag = 1;
    private const int SolidArchive = 8;
    private const int NewNaming = 0x10;
    private const int FirstVolume = 0x100;
    private const int MainFlags = VolumeFlag | SolidArchive | NewNaming | FirstVolume;
    private const int DirectoryDictionary = 0xe0;
    private const int LargeSizes = 0x100;
    private const int ExtendedTime = 0x1000;
    private const int LongBlock = 0x8000;
    private const int FileFlags = SplitBefore | SplitAfter | SolidFile | DirectoryDictionary | LargeSizes | ExtendedTime | LongBlock;
    private const int EndFlags = 0x400f;
    private long _metadata;

    private int ReadMain(Stream source, CancellationToken token) {
        source.Position = 0;
        var marker = new byte[7];
        Fill(source, marker, 0, marker.Length, token);
        if (!Rar5Signature.IsRar4(marker, marker.Length))
            throw new NotSupportedException("A legacy RAR volume beginning with the RAR 4 marker is required.");
        byte[] header = ReadHeader(source, token);
        if (header[2] != MainHeader || header.Length < 13) throw Invalid("The legacy RAR main header is missing or truncated.");
        int flags = U16(header, 3);
        if ((flags & ~MainFlags) != 0 || header.Length != 13)
            throw new NotSupportedException("The legacy RAR main header has unsupported flags or extensions.");
        return flags;
    }

    private byte[] ReadHeader(Stream source, CancellationToken token) {
        var prefix = new byte[HeaderPrefixSize];
        Fill(source, prefix, 0, prefix.Length, token);
        int size = U16(prefix, 5);
        if (size < prefix.Length || size - prefix.Length > source.Length - source.Position)
            throw Invalid("The legacy RAR block header has an invalid or truncated extent.");
        int flags = U16(prefix, 3);
        // Historical embedded comments use narrower CRC coverage than this reader's header profile.
        if (prefix[2] == MainHeader && (flags & 2) != 0 || prefix[2] == FileHeader && (flags & 8) != 0)
            throw new NotSupportedException("Legacy RAR embedded comments are unsupported.");
        ArchiveLimits.Add(ref _metadata, 96 + 2L * size, _limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        var header = new byte[size];
        Buffer.BlockCopy(prefix, 0, header, 0, prefix.Length);
        Fill(source, header, prefix.Length, size - prefix.Length, token);
        if ((HeaderChecksum(header) & 0xffff) != U16(header, 0))
            throw Invalid("The legacy RAR block header checksum does not match.");
        return header;
    }

    private FileRecord ReadFile(byte[] header, Stream source) {
        int flags = U16(header, 3);
        if ((flags & ~FileFlags) != 0)
            throw new NotSupportedException("The legacy RAR file header has unsupported flags, including Unicode, encryption or comments.");
        if (header.Length < 32 || (flags & LongBlock) == 0)
            throw Invalid("The legacy RAR file header is truncated or missing its packed-size flag.");
        bool large = (flags & LargeSizes) != 0;
        int nameStart = large ? 40 : 32;
        int nameSize = U16(header, 26);
        if (nameSize == 0 || nameStart > header.Length || nameSize > header.Length - nameStart)
            throw Invalid("The legacy RAR member name lies outside its header.");
        ArchiveLimits.Check(nameSize, _limits.PathLength, nameof(ArchiveExtractionOptions.MaxPathLength));
        int end = nameStart + nameSize;
        int fieldsEnd = (flags & ExtendedTime) != 0 ? ReadExtendedTimeEnd(header, end) : end;
        if (fieldsEnd != header.Length)
            throw new NotSupportedException("The legacy RAR file header has unsupported extra fields.");
        int independentFlags = flags & ~(SolidFile | SplitBefore | SplitAfter | DirectoryDictionary);
        bool version29Header = independentFlags == LongBlock ||
            (independentFlags == (LongBlock | ExtendedTime) && U16(header, end) is 0xc000 or 0xf000);
        int depth = 1;
        for (int i = nameStart; i < end; i++) {
            if (header[i] < 0x20 || header[i] > 0x7e)
                throw new NotSupportedException("Legacy RAR filenames must use the supported ASCII encoding.");
            if (header[i] is (byte)'/' or (byte)'\\') depth++;
        }
        ArchiveLimits.Check(depth, _limits.Depth, nameof(ArchiveExtractionOptions.MaxPathDepth));
        string name = Encoding.ASCII.GetString(header, nameStart, nameSize);
        long packed = ReadExtent(header, 7, large ? 32 : null);
        long unpacked = ReadExtent(header, 11, large ? 36 : null);
        if (!_limits.DeferRarLegacyEntrySizeLimitUntilRead) _limits.CheckEntry(unpacked);
        if (packed > source.Length - source.Position)
            throw Invalid("The legacy RAR packed member extends beyond its volume.");
        byte method = header[25];
        bool directory = (flags & DirectoryDictionary) == DirectoryDictionary;
        if (directory && (packed != 0 || unpacked != 0 || method != Stored || U32(header, 16) != 0 ||
            (flags & (SplitBefore | SplitAfter)) != 0))
            throw Invalid("The legacy RAR directory has inconsistent payload or split fields.");
        uint attributes = U32(header, 28);
        byte host = header[15];
        if (host > 5)
            throw new NotSupportedException("The legacy RAR member host system is unsupported.");
        uint unixType = host == 3 ? attributes & 0xf000 : 0;
        if (host == 3 && unixType is not (0 or 0x4000 or 0x8000) ||
            host <= 2 && (attributes & 8) != 0)
            throw new NotSupportedException("Legacy RAR links, volume labels and special files are unsupported.");
        if (unixType == 0x4000 && !directory || unixType == 0x8000 && directory ||
            host <= 2 && (attributes & 0x10) != 0 && !directory)
            throw Invalid("The legacy RAR member kind disagrees with its host attributes.");
        return new FileRecord(name, packed, unpacked, U32(header, 16), U32(header, 20), host,
            attributes, header[24], method, flags, directory, version29Header);
    }

    private static int ReadExtendedTimeEnd(byte[] header, int cursor) {
        if (header.Length - cursor < 2)
            throw Invalid("The legacy RAR extended-time descriptor is truncated.");
        int descriptor = U16(header, cursor);
        cursor += 2;
        // The high nibble uses the fixed DOS modification time. Other present slots carry their own DOS value.
        for (int shift = 12; shift >= 0; shift -= 4) {
            int field = (descriptor >> shift) & 0x0f;
            if ((field & 8) != 0) cursor += (shift == 12 ? 0 : 4) + (field & 3);
        }
        if (cursor > header.Length)
            throw Invalid("The legacy RAR extended-time fields are truncated.");
        return cursor;
    }

    private static Footer ReadFooter(byte[] header, long offset, int volumeIndex) {
        int flags = U16(header, 3);
        if ((flags & ~EndFlags) != 0)
            throw new NotSupportedException("The legacy RAR end header has unsupported flags.");
        int expected = HeaderPrefixSize + ((flags & 2) != 0 ? 4 : 0) +
            ((flags & 8) != 0 ? 2 : 0) + ((flags & 4) != 0 ? 7 : 0);
        if (header.Length != expected)
            throw Invalid("The legacy RAR end header has an inconsistent size.");
        int cursor = HeaderPrefixSize;
        uint? crc = null;
        if ((flags & 2) != 0) {
            crc = U32(header, cursor);
            cursor += 4;
        }
        if ((flags & 8) != 0) {
            if (U16(header, cursor) != volumeIndex)
                throw Invalid("The legacy RAR volume number does not match its position in the set.");
            cursor += 2;
        }
        for (int i = cursor; i < expected; i++)
            if (header[i] != 0) throw Invalid("The legacy RAR end header has nonzero reserved bytes.");
        return new Footer(offset, crc, flags);
    }

    private static long ReadExtent(byte[] header, int low, int? high) {
        ulong value = U32(header, low);
        if (high is int offset) value |= (ulong)U32(header, offset) << 32;
        if (value > long.MaxValue) throw Invalid("A legacy RAR member size exceeds the supported range.");
        return (long)value;
    }

    private static uint HeaderChecksum(byte[] header) =>
        OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), header, 2, header.Length - 2));

    private static int U16(byte[] bytes, int offset) => bytes[offset] | (bytes[offset + 1] << 8);

    private static uint U32(byte[] bytes, int offset) =>
        (uint)bytes[offset] | ((uint)bytes[offset + 1] << 8) | ((uint)bytes[offset + 2] << 16) | ((uint)bytes[offset + 3] << 24);

    private static void Fill(Stream source, byte[] buffer, int offset, int count, CancellationToken token) {
        int end = offset + count;
        while (offset < end) {
            token.ThrowIfCancellationRequested();
            int read = source.Read(buffer, offset, end - offset);
            if (read == 0) throw Invalid("The legacy RAR volume ended before its declared boundary.");
            offset += read;
        }
    }

    private static OfficeInvalidFileException Invalid(string message) => ArchiveCorruption.Create(message);

    internal readonly record struct FileRecord(string Name, long Packed, long Unpacked, uint Crc, uint Time,
        byte Host, uint Attributes, byte Version, byte Method, int Flags, bool IsDirectory, bool Version29Header) {
        internal int DictionaryBytes => 65536 << ((Flags & DirectoryDictionary) >> 5);
        internal bool StartsContinuation => (Flags & SplitBefore) != 0;
        internal bool HasContinuation => (Flags & SplitAfter) != 0;
        internal bool HasSolidDependency => (Flags & SolidFile) != 0;
        internal bool HasDependency => (Flags & (SplitBefore | SplitAfter | SolidFile)) != 0;

        internal bool Matches(FileRecord other) => string.Equals(Name, other.Name, StringComparison.Ordinal) &&
            Unpacked == other.Unpacked && Time == other.Time && Host == other.Host && Attributes == other.Attributes &&
            Version == other.Version && Method == other.Method && (Flags & ~(SplitBefore | SplitAfter)) ==
            (other.Flags & ~(SplitBefore | SplitAfter));
    }

    private readonly record struct Footer(long Offset, uint? Crc, int Flags) {
        internal bool HasNext => (Flags & 1) != 0;
    }
}
