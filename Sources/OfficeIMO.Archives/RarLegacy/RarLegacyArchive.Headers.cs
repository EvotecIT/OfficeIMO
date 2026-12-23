using OfficeIMO.Archives.Rar5;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.RarLegacy;

internal sealed partial class RarLegacyArchive {
    private const byte MainHeader = 0x73;
    private const byte FileHeader = 0x74;
    private const byte CommentBlock = 0x75;
    private const byte ServiceHeader = 0x7a;
    private const byte EndHeader = 0x7b;
    private const int HeaderPrefixSize = 7;
    private const int SplitBefore = 1;
    private const int SplitAfter = 2;
    private const int SolidFile = 0x10;
    private const int VolumeFlag = 1;
    private const int SolidArchive = 8;
    private const int NewNaming = 0x10;
    private const int FirstVolume = 0x100;
    private const int MainComment = 2;
    private const int RecoveryRecord = 0x40;
    private const int EncryptedHeaders = 0x80;
    private const int EncryptionVersion = 0x200;
    /// <summary>Main flags that say nothing about how members are compressed or split.</summary>
    private const int NeutralMainFlags = MainComment | RecoveryRecord | EncryptedHeaders | EncryptionVersion;
    private const int MainFlags = VolumeFlag | SolidArchive | NewNaming | FirstVolume | NeutralMainFlags;
    private const int MainHeaderSize = 13;
    private const int EncryptedMember = 4;
    private const int FileComment = 8;
    private const int UnicodeName = 0x200;
    private const int SaltField = 0x400;
    private const int OldVersion = 0x800;
    /// <summary>File flags for the name, comment and cipher, which leave the packed stream itself unchanged.</summary>
    private const int NeutralFileFlags = EncryptedMember | FileComment | UnicodeName | SaltField | OldVersion;
    private const int DirectoryDictionary = 0xe0;
    private const int LargeSizes = 0x100;
    private const int ExtendedTime = 0x1000;
    private const int LongBlock = 0x8000;
    private const int FileFlags = SplitBefore | SplitAfter | SolidFile | DirectoryDictionary | LargeSizes | ExtendedTime | LongBlock | NeutralFileFlags;
    private const int EndFlags = 0x400f;
    private long _metadata;

    private int ReadMain(Stream source, CancellationToken token) {
        source.Position = 0;
        var marker = new byte[7];
        Fill(source, marker, 0, marker.Length, token);
        if (!Rar5Signature.IsRar4(marker, marker.Length))
            throw new NotSupportedException("A legacy RAR volume beginning with the RAR 4 marker is required.");
        byte[] header = ReadPlainHeader(source, token);
        if (header[2] != MainHeader || header.Length < MainHeaderSize) throw Invalid("The legacy RAR main header is missing or truncated.");
        int flags = U16(header, 3);
        bool comment = (flags & MainComment) != 0;
        if (comment && !IsCommentBlock(header, MainHeaderSize)) throw UnsupportedComment();
        // An embedded comment is outside the checksum. Readers disagree about a trailing encryption-version byte.
        if (!Matches(header, MainHeaderSize) && (comment || !Matches(header, header.Length))) throw InvalidHeaderChecksum();
        if ((flags & ~MainFlags) != 0 || !comment && header.Length != MainHeaderSize
            && !((flags & EncryptionVersion) != 0 && header.Length == MainHeaderSize + 1))
            throw new NotSupportedException("The legacy RAR main header has unsupported flags or extensions.");
        if (comment) RememberEmbeddedComment(header, MainHeaderSize);
        return flags;
    }

    private byte[] ReadPlainHeader(Stream source, CancellationToken token) {
        var prefix = new byte[HeaderPrefixSize];
        Fill(source, prefix, 0, prefix.Length, token);
        int size = U16(prefix, 5);
        if (size < prefix.Length || size - prefix.Length > source.Length - source.Position)
            throw Invalid("The legacy RAR block header has an invalid or truncated extent.");
        var header = AllocateHeader(size);
        Buffer.BlockCopy(prefix, 0, header, 0, prefix.Length);
        Fill(source, header, prefix.Length, size - prefix.Length, token);
        return header;
    }

    private byte[] AllocateHeader(int size) {
        ArchiveLimits.Add(ref _metadata, 96 + 2L * size, _limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
        return new byte[size];
    }

    /// <summary>Reads and checks one block after the main header. The checksum coverage of the old blocks 0x75 to 0x79 is
    /// not published, so a mismatch there is only treated as damage behind encryption, where it means a wrong password.</summary>
    private byte[] ReadBlock(Stream source, bool encrypted, CancellationToken token) {
        long offset = source.Position;
        byte[] header = encrypted ? ReadEncryptedHeader(source, token) : ReadPlainHeader(source, token);
        if (IsOldBlock(header[2]) && !encrypted) return header;
        bool whole = Matches(header, header.Length);
        if (header[2] is not (FileHeader or ServiceHeader)) {
            if (whole) return header;
        } else {
            int end = FieldsEnd(header);
            if (header[2] == FileHeader && (U16(header, 3) & FileComment) != 0) {
                if (end < 0 || !IsCommentBlock(header, end)) throw UnsupportedComment();
                if (Matches(header, end)) return header;
            } else if (whole || end >= 0 && Matches(header, end)) {
                return header;
            }
        }
        throw encrypted ? RejectedHeader(offset) : InvalidHeaderChecksum();
    }

    /// <summary>Skips a service record or an old block with its data by the declared sizes. Neither is a member.</summary>
    private static void SkipBlock(byte[] header, Stream source) {
        int flags = U16(header, 3);
        bool service = header[2] == ServiceHeader, large = service && (flags & LargeSizes) != 0;
        long data = 0;
        if (service || (flags & LongBlock) != 0) {
            if (header.Length < (large ? 40 : service ? 32 : 11)) throw Invalid("The legacy RAR service block header is truncated.");
            data = ReadExtent(header, 7, large ? 32 : null);
        }
        if (data > source.Length - source.Position) throw Invalid("The legacy RAR service block extends beyond its volume.");
        source.Position += data;
    }

    private static bool IsOldBlock(byte type) => type is >= CommentBlock and < ServiceHeader;

    /// <summary>The offset after the last known field of a file or service header, or -1 when a field lies outside it.</summary>
    private static int FieldsEnd(byte[] header) {
        if (header.Length < 32) return -1;
        int flags = U16(header, 3);
        int end = ((flags & LargeSizes) != 0 ? 40 : 32) + U16(header, 26) + ((flags & SaltField) != 0 ? RarLegacyKeys.SaltBytes : 0);
        if (end > header.Length) return -1;
        return (flags & ExtendedTime) != 0 ? ExtendedTimeEnd(header, end) : end;
    }

    private static bool IsCommentBlock(byte[] header, int offset) => header.Length - offset >= 13
        && header[offset + 2] == CommentBlock && U16(header, offset + 5) == header.Length - offset;

    private static bool Matches(byte[] header, int end) => (Checksum(header, 2, end - 2) & 0xffff) == U16(header, 0);

    private static uint Checksum(byte[] data, int offset, int count) =>
        OfficeCrc32.Complete(OfficeCrc32.Append(OfficeCrc32.Begin(), data, offset, count));

    private static OfficeInvalidFileException InvalidHeaderChecksum() => Invalid("The legacy RAR block header checksum does not match.");

    private static NotSupportedException UnsupportedComment() =>
        new("The legacy RAR header declares an embedded comment in an unsupported layout.");

    private FileRecord ReadFile(byte[] header, Stream source) {
        int flags = U16(header, 3);
        if ((flags & ~FileFlags) != 0)
            throw new NotSupportedException("The legacy RAR file header has unsupported flags.");
        if (header.Length < 32 || (flags & LongBlock) == 0)
            throw Invalid("The legacy RAR file header is truncated or missing its packed-size flag.");
        bool large = (flags & LargeSizes) != 0;
        int nameStart = large ? 40 : 32;
        int nameSize = U16(header, 26);
        if (nameSize == 0 || nameStart > header.Length || nameSize > header.Length - nameStart)
            throw Invalid("The legacy RAR member name lies outside its header.");
        int end = nameStart + nameSize;
        byte[]? salt = null;
        if ((flags & SaltField) != 0) {
            if (header.Length - end < RarLegacyKeys.SaltBytes) throw Invalid("The legacy RAR member salt lies outside its header.");
            salt = new byte[RarLegacyKeys.SaltBytes];
            Buffer.BlockCopy(header, end, salt, 0, salt.Length);
            end += salt.Length;
        }
        // Bytes after the known fields have no published meaning and were covered by the checksum rule.
        if ((flags & ExtendedTime) != 0 && ExtendedTimeEnd(header, end) < 0)
            throw Invalid(header.Length - end < 2 ? "The legacy RAR extended-time descriptor is truncated."
                : "The legacy RAR extended-time fields are truncated.");
        int independentFlags = flags & ~(SolidFile | SplitBefore | SplitAfter | DirectoryDictionary | NeutralFileFlags);
        bool version29Header = independentFlags == LongBlock ||
            (independentFlags == (LongBlock | ExtendedTime) && U16(header, end) is 0xc000 or 0xf000);
        string name = RarLegacyNames.DecodeName(header, nameStart, nameSize, (flags & UnicodeName) != 0, _limits.ZipLegacyCodePage);
        ArchiveLimits.Check(name.Length, _limits.PathLength, nameof(ArchiveExtractionOptions.MaxPathLength));
        ArchiveLimits.Check(name.Count(character => character is '/' or '\\') + 1, _limits.Depth, nameof(ArchiveExtractionOptions.MaxPathDepth));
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
        if (host == 3 && unixType is not (0 or 0x4000 or 0x8000 or 0xa000) ||
            host <= 2 && (attributes & 8) != 0)
            throw new NotSupportedException("Legacy RAR volume labels and special files are unsupported.");
        if (unixType == 0x4000 && !directory || unixType is 0x8000 or 0xa000 && directory ||
            host <= 2 && (attributes & 0x10) != 0 && !directory)
            throw Invalid("The legacy RAR member kind disagrees with its host attributes.");
        return new FileRecord(name, packed, unpacked, U32(header, 16), U32(header, 20), host,
            attributes, header[24], method, flags, directory, version29Header,
            (flags & EncryptedMember) != 0 ? salt ?? Array.Empty<byte>() : null);
    }

    private static int ExtendedTimeEnd(byte[] header, int cursor) {
        if (header.Length - cursor < 2) return -1;
        int descriptor = U16(header, cursor);
        cursor += 2;
        // The high nibble uses the fixed DOS modification time. Other present slots carry their own DOS value.
        for (int shift = 12; shift >= 0; shift -= 4) {
            int field = (descriptor >> shift) & 0x0f;
            if ((field & 8) != 0) cursor += (shift == 12 ? 0 : 4) + (field & 3);
        }
        return cursor > header.Length ? -1 : cursor;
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
        byte Host, uint Attributes, byte Version, byte Method, int Flags, bool IsDirectory, bool Version29Header, byte[]? Salt) {
        internal int DictionaryBytes => 65536 << ((Flags & DirectoryDictionary) >> 5);
        internal ArchiveEntryKind Kind => IsDirectory ? ArchiveEntryKind.Directory
            : Host == 3 && (Attributes & 0xf000) == 0xa000 ? ArchiveEntryKind.SymbolicLink : ArchiveEntryKind.File;
        /// <summary>The salt says that the data is encrypted. It is empty when the header carries none.</summary>
        internal bool IsEncrypted => Salt != null;
        /// <summary>Version 29 introduced AES. Earlier versions name older ciphers, for stored data too.</summary>
        internal bool UsesAes => IsEncrypted && Version is 29 or 36;
        internal bool StartsContinuation => (Flags & SplitBefore) != 0;
        internal bool HasContinuation => (Flags & SplitAfter) != 0;
        internal bool HasSolidDependency => (Flags & SolidFile) != 0;
        internal bool HasDependency => (Flags & (SplitBefore | SplitAfter | SolidFile)) != 0;

        internal bool Matches(FileRecord other) => string.Equals(Name, other.Name, StringComparison.Ordinal) &&
            Unpacked == other.Unpacked && Time == other.Time && Host == other.Host && Attributes == other.Attributes &&
            Version == other.Version && Method == other.Method && (Flags & ~(SplitBefore | SplitAfter | FileComment)) ==
            (other.Flags & ~(SplitBefore | SplitAfter | FileComment)) && (Salt == null || Salt.SequenceEqual(other.Salt!));
    }

    private readonly record struct Footer(long Offset, uint? Crc, int Flags) {
        internal bool HasNext => (Flags & 1) != 0;
    }
}
