using OfficeIMO.Archives.Xar;

namespace OfficeIMO.Archives;

/// <summary>Reads one binary, SVR4 newc/crc or POSIX portable ASCII cpio archive through its trailer.</summary>
internal static class CpioArchiveDirectory {
    private const int AsciiMagicLength = 6;
    private const int BinaryHeaderLength = 26;
    private const int NewHeaderLength = 110;
    private const int OldHeaderLength = 76;
    private const int FileTypeMask = 0xf000;
    private const string Trailer = "TRAILER!!!";
    private static readonly byte[] TrailerName = System.Text.Encoding.ASCII.GetBytes(Trailer);

    private enum Profile { Unknown, Newc, Crc, Odc, BinaryLittleEndian, BinaryBigEndian }

    internal static bool HasSignature(byte[] data, int length) => DetectProfile(data, length) != Profile.Unknown;

    internal static bool HasImplausibleBinaryStart(byte[] header, int available, long archiveLength) {
        Profile profile = DetectProfile(header, available);
        if (profile is not (Profile.BinaryLittleEndian or Profile.BinaryBigEndian)) return false;
        if (available < BinaryHeaderLength) return true;
        bool littleEndian = profile == Profile.BinaryLittleEndian;
        int nameLength = BinaryWord(header, 20, littleEndian);
        long size = BinaryDoubleWord(header, 22, littleEndian);
        int nameEnd = BinaryHeaderLength + nameLength;
        long recordEnd = ((nameEnd + 1) & ~1) + ((size + 1) & ~1L);
        return nameLength < 2 || size > int.MaxValue || recordEnd > archiveLength
            || (nameEnd <= available && header[nameEnd - 1] != 0);
    }

    internal static string? RelativeName(string name) {
        int start = 0;
        // cpio writers commonly name input paths relative to the root entry ".".
        while (start + 2 <= name.Length && name[start] == '.' && name[start + 1] == '/') start += 2;
        string value = start == 0 ? name : name.Substring(start);
        return value.Length == 0 || value == "." ? null : value;
    }

    /// <summary>Reads the archive at the current position. An installer payload adds its component folder to the names and the
    /// conventions of the macOS packaging tools.</summary>
    internal static void Read(PackageArchiveIndex archive, CancellationToken token, InstallerPayload? installer = null) {
        var header = new byte[NewHeaderLength];
        long start = archive.Position;
        archive.Fill(header, AsciiMagicLength, token);
        Profile profile = DetectProfile(header, AsciiMagicLength);
        if (profile == Profile.Unknown) throw archive.Corrupt(start, "a supported cpio signature");
        bool binary = profile is Profile.BinaryLittleEndian or Profile.BinaryBigEndian;
        bool newAscii = profile is Profile.Newc or Profile.Crc;
        int headerLength = binary ? BinaryHeaderLength : newAscii ? NewHeaderLength : OldHeaderLength;
        int alignment = binary ? 2 : newAscii ? 4 : 1;
        var hardLinks = new Dictionary<(long Device, long Minor, long Inode), List<int>>();
        archive.Position = start;
        int first = archive.Entries.Count;
        (long Device, long Minor, long Inode) previous = default;
        while (true) {
            long headerOffset = archive.Position;
            archive.ChargeWork(headerLength);
            archive.Fill(header, headerLength, token);
            if (DetectProfile(header, headerLength) != profile)
                throw archive.Corrupt(headerOffset, "a cpio header of the preceding profile and byte order");
            Fields fields = profile switch {
                Profile.Odc => OldFields(archive, header, headerOffset),
                Profile.BinaryLittleEndian or Profile.BinaryBigEndian =>
                    BinaryFields(archive, header, headerOffset, profile == Profile.BinaryLittleEndian),
                _ => NewFields(archive, header, headerOffset, profile == Profile.Crc)
            };
            string name = ReadName(archive, fields.NameLength, token);
            ReadAlignment(archive, header, start, alignment, newAscii, token);
            if (fields.Size == 0 && fields.Checksum.GetValueOrDefault() != 0)
                throw archive.Corrupt(headerOffset + 102, "a zero checksum for an empty cpio record");
            if (name == Trailer) {
                if (binary && fields.NameLength != TrailerName.Length + 1)
                    throw archive.Corrupt(headerOffset + 20, "an eleven-byte binary cpio trailer name");
                if (fields.Size != 0) throw archive.Corrupt(headerOffset, "an empty cpio archive trailer");
                ReadTrailingPadding(archive, token);
                break;
            }

            long dataOffset = archive.Position;
            archive.CheckSpan(dataOffset, fields.Size);
            ArchiveEntryKind kind = Kind(fields.Mode);
            var identity = (fields.Device, fields.DeviceMinor, fields.Inode);
            if (installer != null) {
                name = InstallerName(installer.Folder, name);
                ArchiveLimits.Check(name.Length, archive.PathLength, nameof(ArchiveReaderOptions.MaxPathLength));
                if (installer.Segmented && kind == ArchiveEntryKind.File && fields.Checksum == null && identity == previous && archive.Entries.Count > first
                    && archive.Entries[archive.Entries.Count - 1] is { Kind: ArchiveEntryKind.File } last && last.RawName == name) {
                    archive.ExtendLastMember(dataOffset, fields.Size);
                    archive.Position = dataOffset + fields.Size;
                    ReadAlignment(archive, header, start, alignment, newAscii, token);
                    continue;
                }
                previous = identity;
            }
            string? target = null;
            bool damagedLink = false;
            if (kind == ArchiveEntryKind.SymbolicLink) {
                target = ReadLink(archive, fields.Size, token, out uint sum);
                // GNU cpio leaves the checksum of a link at zero.
                damagedLink = fields.Checksum.GetValueOrDefault() != 0 && fields.Checksum != sum;
            } else if (kind != ArchiveEntryKind.File && fields.Size != 0) {
                throw archive.Corrupt(dataOffset, "a zero-sized cpio directory or special file");
            }
            if (kind == ArchiveEntryKind.File && fields.Links > 1) {
                archive.ChargeMetadata(80);
                if (!hardLinks.TryGetValue(identity, out List<int>? ordinals)) hardLinks.Add(identity, ordinals = new List<int>());
                ordinals.Add(archive.Entries.Count);
            }
            long length = kind == ArchiveEntryKind.SymbolicLink ? 0 : fields.Size;
            archive.Add(name, dataOffset, length, kind, DateTimeOffset.FromUnixTimeSeconds(fields.Time), fields.Mode & 4095,
                fields.Checksum, target, new ArchiveOwner(null, null, (ulong)fields.UserId, (ulong)fields.GroupId));
            if (damagedLink) archive.MarkDamagedLink();
            archive.Position = dataOffset + fields.Size;
            ReadAlignment(archive, header, start, alignment, newAscii, token);
        }

        if (installer != null) InstallerPayloadLinks.Resolve(archive, first, hardLinks.Values, token);
        foreach (List<int> group in hardLinks.Values) {
            if (group.Count < 2) continue;
            int source = group[0];
            foreach (int ordinal in group) {
                token.ThrowIfCancellationRequested();
                if (archive.Entries[ordinal].Length == 0) continue;
                if (archive.Entries[source].Length == 0) source = ordinal;
                else if (ordinal != source && newAscii && installer == null)
                    throw archive.Corrupt(archive.PayloadOffset(ordinal), "one cpio hard link payload per inode");
            }
            foreach (int ordinal in group) {
                token.ThrowIfCancellationRequested();
                if (ordinal != source) archive.MarkHardLink(ordinal, archive.Entries[source].RawName);
            }
        }
    }

    private static string InstallerName(string folder, string name) {
        if (folder.Length == 0) return name;
        return RelativeName(name) is { } relative ? folder + "/" + relative : folder;
    }

    private static Fields BinaryFields(PackageArchiveIndex archive, byte[] header, long offset, bool littleEndian) {
        int Word(int position) => BinaryWord(header, position, littleEndian);
        long size = BinaryDoubleWord(header, 22, littleEndian);
        if (size > int.MaxValue) throw archive.Corrupt(offset + 22, "a binary cpio file size through 2,147,483,647 bytes");
        long modified = BinaryDoubleWord(header, 16, littleEndian);
        return new Fields(Word(2), 0, Word(4), Word(6), Word(12), modified, Word(20), size, null, Word(8), Word(10));
    }

    private static int BinaryWord(byte[] header, int position, bool littleEndian) =>
        littleEndian ? header[position] | header[position + 1] << 8 : header[position] << 8 | header[position + 1];

    // The archive byte order applies to each word. The high word comes first in both byte orders.
    private static long BinaryDoubleWord(byte[] header, int position, bool littleEndian) =>
        ((long)BinaryWord(header, position, littleEndian) << 16) + BinaryWord(header, position + 2, littleEndian);

    private static Fields NewFields(PackageArchiveIndex archive, byte[] header, long offset, bool checksummed) {
        long Number(int position) => archive.Number(header, position, 8, 16, offset + position);
        long inode = Number(6);
        long mode = Number(14);
        long user = Number(22);
        long group = Number(30);
        long links = Number(38);
        long time = Number(46);
        long size = Number(54);
        long device = Number(62);
        long minor = Number(70);
        Number(78);
        Number(86);
        long nameLength = Number(94);
        uint checksum = (uint)Number(102);
        if (!checksummed && checksum != 0) throw archive.Corrupt(offset + 102, "a zero newc checksum field");
        return new Fields(device, minor, inode, (int)(mode & 0xffff), links, time, nameLength, size, checksummed ? checksum : null, user, group);
    }

    private static Fields OldFields(PackageArchiveIndex archive, byte[] header, long offset) {
        long Number(int position, int count = 6) => archive.Number(header, position, count, 8, offset + position);
        long device = Number(6);
        long inode = Number(12);
        int mode = (int)Number(18);
        long user = Number(24);
        long group = Number(30);
        long links = Number(36);
        Number(42);
        long time = Number(48, 11);
        long nameLength = Number(59);
        long size = Number(65, 11);
        return new Fields(device, 0, inode, mode, links, time, nameLength, size, null, user, group);
    }

    private static string ReadName(PackageArchiveIndex archive, long length, CancellationToken token) {
        long offset = archive.Position;
        if (length < 2) throw archive.Corrupt(offset, "a cpio filename followed by NUL");
        archive.CheckSpan(offset, length);
        // Names may carry extra terminal NUL bytes to align payloads.
        ArchiveLimits.Check(length, Math.Min(int.MaxValue, 4L * Math.Max(archive.PathLength, Trailer.Length) + 4),
            nameof(ArchiveReaderOptions.MaxPathLength));
        archive.ChargeMetadata(length);
        archive.ChargeWork(length);
        var buffer = new byte[checked((int)length)];
        archive.Fill(buffer, buffer.Length, token);
        if (buffer[buffer.Length - 1] != 0) throw archive.Corrupt(offset, "a NUL-terminated cpio filename");
        int used = buffer.Length - 1;
        while (used > 0 && buffer[used - 1] == 0) used--;
        if (used == TrailerName.Length && IsTrailer(buffer)) return Trailer;
        return archive.DecodeName(buffer, 0, used, offset);
    }

    private static bool IsTrailer(byte[] name) {
        for (int i = 0; i < TrailerName.Length; i++) if (name[i] != TrailerName[i]) return false;
        return true;
    }

    private static string ReadLink(PackageArchiveIndex archive, long length, CancellationToken token, out uint sum) {
        long offset = archive.Position;
        ArchiveLimits.Check(length, Math.Min(int.MaxValue, 4L * archive.PathLength), nameof(ArchiveReaderOptions.MaxPathLength));
        archive.ChargeMetadata(length);
        archive.ChargeWork(length);
        var target = new byte[checked((int)length)];
        archive.Fill(target, target.Length, token);
        sum = 0;
        foreach (byte value in target) sum = unchecked(sum + value);
        return archive.DecodeName(target, 0, target.Length, offset);
    }

    private static void ReadAlignment(PackageArchiveIndex archive, byte[] buffer, long start, int alignment, bool requireZero,
        CancellationToken token) {
        int padding = (int)((alignment - (archive.Position - start) % alignment) % alignment);
        if (padding != 0) ReadPadding(archive, buffer, padding, token, requireZero);
    }

    private static void ReadTrailingPadding(PackageArchiveIndex archive, CancellationToken token) {
        var buffer = new byte[8192];
        while (archive.Position < archive.Length)
            ReadPadding(archive, buffer, (int)Math.Min(buffer.Length, archive.Length - archive.Position), token);
    }

    private static void ReadPadding(PackageArchiveIndex archive, byte[] buffer, int count, CancellationToken token, bool requireZero = true) {
        long offset = archive.Position;
        archive.ChargeWork(count);
        archive.Fill(buffer, count, token);
        if (!requireZero) return;
        for (int i = 0; i < count; i++) if (buffer[i] != 0) throw archive.Corrupt(offset + i, "zero cpio padding");
    }

    private static ArchiveEntryKind Kind(int mode) => (mode & FileTypeMask) switch {
        0x8000 => ArchiveEntryKind.File,
        0x4000 => ArchiveEntryKind.Directory,
        0xa000 => ArchiveEntryKind.SymbolicLink,
        _ => ArchiveEntryKind.Special
    };

    private static Profile DetectProfile(byte[] data, int length) {
        if (length >= 2) {
            if (data[0] == 0xc7 && data[1] == 0x71) return Profile.BinaryLittleEndian;
            if (data[0] == 0x71 && data[1] == 0xc7) return Profile.BinaryBigEndian;
        }
        if (length < AsciiMagicLength || data[0] != '0' || data[1] != '7' || data[2] != '0' || data[3] != '7'
            || data[4] != '0') return Profile.Unknown;
        return data[5] switch {
            (byte)'1' => Profile.Newc,
            (byte)'2' => Profile.Crc,
            (byte)'7' => Profile.Odc,
            _ => Profile.Unknown
        };
    }

    private readonly struct Fields {
        internal Fields(long device, long deviceMinor, long inode, int mode, long links, long time, long nameLength,
            long size, uint? checksum, long userId, long groupId) {
            Device = device; DeviceMinor = deviceMinor; Inode = inode; Mode = mode; Links = links; Time = time;
            NameLength = nameLength; Size = size; Checksum = checksum; UserId = userId; GroupId = groupId;
        }
        internal long Device { get; }
        internal long DeviceMinor { get; }
        internal long Inode { get; }
        internal int Mode { get; }
        internal long Links { get; }
        internal long Time { get; }
        internal long NameLength { get; }
        internal long Size { get; }
        internal uint? Checksum { get; }
        internal long UserId { get; }
        internal long GroupId { get; }
    }
}
