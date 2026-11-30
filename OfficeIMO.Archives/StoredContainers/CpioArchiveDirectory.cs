namespace OfficeIMO.Archives;

/// <summary>Reads one SVR4 newc/crc or POSIX portable ASCII cpio archive through its trailer.</summary>
internal static class CpioArchiveDirectory {
    private const int MagicLength = 6;
    private const int NewHeaderLength = 110;
    private const int OldHeaderLength = 76;
    private const int FileTypeMask = 0xf000;
    private const string Trailer = "TRAILER!!!";
    private static readonly byte[] TrailerName = System.Text.Encoding.ASCII.GetBytes(Trailer);

    internal static bool HasSignature(byte[] data, int length) => length >= MagicLength && Profile(data) != 0;

    internal static string? RelativeName(string name) {
        int start = 0;
        // cpio writers commonly name input paths relative to the root entry ".".
        while (start + 2 <= name.Length && name[start] == '.' && name[start + 1] == '/') start += 2;
        string value = start == 0 ? name : name.Substring(start);
        return value.Length == 0 || value == "." ? null : value;
    }

    internal static void Read(PackageArchiveIndex archive, CancellationToken token) {
        var header = new byte[NewHeaderLength];
        archive.Fill(header, MagicLength, token);
        int profile = Profile(header);
        if (profile == 0) throw archive.Corrupt(0, "an ASCII cpio signature");
        int headerLength = profile == 7 ? OldHeaderLength : NewHeaderLength;
        var hardLinks = new Dictionary<(long Device, long Minor, long Inode), List<int>>();
        archive.Position = 0;
        while (true) {
            long headerOffset = archive.Position;
            archive.ChargeWork(headerLength);
            archive.Fill(header, headerLength, token);
            if (Profile(header) != profile) throw archive.Corrupt(headerOffset, "a cpio header of the preceding profile");
            Fields fields = profile == 7 ? OldFields(archive, header, headerOffset) : NewFields(archive, header, headerOffset, profile == 2);
            string name = ReadName(archive, fields.NameLength, token);
            if (profile != 7) ReadAlignment(archive, header, token);
            if (fields.Size == 0 && fields.Checksum.GetValueOrDefault() != 0)
                throw archive.Corrupt(headerOffset + 102, "a zero checksum for an empty cpio record");
            if (name == Trailer) {
                if (fields.Size != 0) throw archive.Corrupt(headerOffset, "an empty cpio archive trailer");
                ReadTrailingPadding(archive, token);
                break;
            }

            long dataOffset = archive.Position;
            archive.CheckSpan(dataOffset, fields.Size);
            ArchiveEntryKind kind = Kind(fields.Mode);
            string? target = null;
            if (kind == ArchiveEntryKind.SymbolicLink) {
                target = ReadLink(archive, fields.Size, token);
            } else if (kind != ArchiveEntryKind.File && fields.Size != 0) {
                throw archive.Corrupt(dataOffset, "a zero-sized cpio directory or special file");
            }
            if (kind == ArchiveEntryKind.File && fields.Links > 1) {
                archive.ChargeMetadata(80);
                var identity = (fields.Device, fields.DeviceMinor, fields.Inode);
                if (!hardLinks.TryGetValue(identity, out List<int>? ordinals)) hardLinks.Add(identity, ordinals = new List<int>());
                ordinals.Add(archive.Entries.Count);
            }
            long length = kind == ArchiveEntryKind.SymbolicLink ? 0 : fields.Size;
            archive.Add(name, dataOffset, length, kind, DateTimeOffset.FromUnixTimeSeconds(fields.Time), fields.Mode & 4095,
                fields.Checksum, target);
            archive.Position = dataOffset + fields.Size;
            if (profile != 7) ReadAlignment(archive, header, token);
        }

        foreach (List<int> group in hardLinks.Values) {
            int source = group[0];
            foreach (int ordinal in group) {
                token.ThrowIfCancellationRequested();
                if (archive.Entries[ordinal].Length == 0) continue;
                if (archive.Entries[source].Length == 0) source = ordinal;
                else if (ordinal != source && profile != 7) throw archive.Corrupt(archive.PayloadOffset(ordinal), "one cpio hard link payload per inode");
            }
            foreach (int ordinal in group) {
                token.ThrowIfCancellationRequested();
                if (ordinal != source) archive.MarkHardLink(ordinal, archive.Entries[source].RawName);
            }
        }
    }

    private static Fields NewFields(PackageArchiveIndex archive, byte[] header, long offset, bool checksummed) {
        long Number(int position) => archive.Number(header, position, 8, 16, offset + position);
        long inode = Number(6);
        long mode = Number(14);
        Number(22);
        Number(30);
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
        return new Fields(device, minor, inode, (int)(mode & 0xffff), links, time, nameLength, size, checksummed ? checksum : null);
    }

    private static Fields OldFields(PackageArchiveIndex archive, byte[] header, long offset) {
        long Number(int position, int count = 6) => archive.Number(header, position, count, 8, offset + position);
        long device = Number(6);
        long inode = Number(12);
        int mode = (int)Number(18);
        Number(24);
        Number(30);
        long links = Number(36);
        Number(42);
        long time = Number(48, 11);
        long nameLength = Number(59);
        long size = Number(65, 11);
        return new Fields(device, 0, inode, mode, links, time, nameLength, size, null);
    }

    private static string ReadName(PackageArchiveIndex archive, long length, CancellationToken token) {
        long offset = archive.Position;
        if (length < 2) throw archive.Corrupt(offset, "a cpio filename followed by NUL");
        archive.CheckSpan(offset, length);
        // Names may carry extra terminal NUL bytes to align payloads.
        ArchiveLimits.Check(length, Math.Min(int.MaxValue, 4L * Math.Max(archive.PathLength, Trailer.Length) + 4),
            nameof(ArchiveInspectionOptions.MaxPathLength));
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

    private static string ReadLink(PackageArchiveIndex archive, long length, CancellationToken token) {
        long offset = archive.Position;
        ArchiveLimits.Check(length, Math.Min(int.MaxValue, 4L * archive.PathLength), nameof(ArchiveInspectionOptions.MaxPathLength));
        archive.ChargeMetadata(length);
        archive.ChargeWork(length);
        var target = new byte[checked((int)length)];
        archive.Fill(target, target.Length, token);
        return archive.DecodeName(target, 0, target.Length, offset);
    }

    private static void ReadAlignment(PackageArchiveIndex archive, byte[] buffer, CancellationToken token) {
        int padding = (int)((4 - (archive.Position & 3)) & 3);
        if (padding != 0) ReadPadding(archive, buffer, padding, token);
    }

    private static void ReadTrailingPadding(PackageArchiveIndex archive, CancellationToken token) {
        var buffer = new byte[8192];
        while (archive.Position < archive.Length)
            ReadPadding(archive, buffer, (int)Math.Min(buffer.Length, archive.Length - archive.Position), token);
    }

    private static void ReadPadding(PackageArchiveIndex archive, byte[] buffer, int count, CancellationToken token) {
        long offset = archive.Position;
        archive.ChargeWork(count);
        archive.Fill(buffer, count, token);
        for (int i = 0; i < count; i++) if (buffer[i] != 0) throw archive.Corrupt(offset + i, "zero cpio padding");
    }

    private static ArchiveEntryKind Kind(int mode) => (mode & FileTypeMask) switch {
        0x8000 => ArchiveEntryKind.File,
        0x4000 => ArchiveEntryKind.Directory,
        0xa000 => ArchiveEntryKind.SymbolicLink,
        _ => ArchiveEntryKind.Special
    };

    private static int Profile(byte[] data) {
        if (data[0] != '0' || data[1] != '7' || data[2] != '0' || data[3] != '7' || data[4] != '0') return 0;
        return data[5] is (byte)'1' or (byte)'2' or (byte)'7' ? data[5] - '0' : 0;
    }

    private readonly struct Fields {
        internal Fields(long device, long deviceMinor, long inode, int mode, long links, long time, long nameLength,
            long size, uint? checksum) {
            Device = device; DeviceMinor = deviceMinor; Inode = inode; Mode = mode; Links = links; Time = time;
            NameLength = nameLength; Size = size; Checksum = checksum;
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
    }
}
