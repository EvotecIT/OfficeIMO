namespace OfficeIMO.Archives.LinuxPackages;

/// <summary>Indexes an RPM payload and describes each member from the package header, which holds the owners, digests and,
/// for payloads with stripped records, everything else too.</summary>
internal static class RpmPayloadDirectory {
    private const int MagicLength = 6;
    private const int StrippedHeaderLength = 14;

    internal static bool HasSignature(byte[] head) => CpioArchiveDirectory.HasSignature(head, head.Length) || IsStripped(head);

    private static bool IsStripped(byte[] head) => head.AsSpan(0, MagicLength).SequenceEqual("07070X"u8);

    internal static void Read(PackageArchiveIndex archive, RpmFileTable files, CancellationToken token) {
        var head = new byte[MagicLength];
        archive.Fill(head, head.Length, token);
        archive.Position = 0;
        var seen = new bool[files.Paths.Length];
        if (IsStripped(head)) {
            ReadStripped(archive, files, seen, token);
        } else {
            CpioArchiveDirectory.Read(archive, token);
            for (int ordinal = 0; ordinal < archive.Entries.Count; ordinal++) {
                token.ThrowIfCancellationRequested();
                ArchiveEntry entry = archive.Entries[ordinal];
                int file = files.Find(entry.RawName)
                    ?? throw ArchiveCorruption.Create("The RPM payload holds " + entry.RawName + ", which its header does not list.");
                Claim(files, seen, file);
                ArchiveEntryKind kind = entry.Kind == ArchiveEntryKind.HardLink ? ArchiveEntryKind.File : entry.Kind;
                if (kind != files.Kind(file) || entry.Kind == ArchiveEntryKind.File && entry.Length != files.Size(file))
                    throw ArchiveCorruption.Create("The RPM payload and header disagree about the type or size of " + entry.RawName + ".");
                Describe(archive, files, ordinal, file, entry.RawName, entry.Kind, entry.Length, entry.LinkTarget);
            }
        }
        // A source package may leave out sources that its licence does not allow it to carry.
        for (int file = 0; file < seen.Length; file++) {
            if (!seen[file] && !files.IsGhost(file) && files.Paths[file].StartsWith("/", StringComparison.Ordinal))
                throw ArchiveCorruption.Create("The RPM payload is missing " + files.Paths[file] + ", which its header lists.");
        }
    }

    private static void ReadStripped(PackageArchiveIndex archive, RpmFileTable files, bool[] seen, CancellationToken token) {
        var header = new byte[StrippedHeaderLength];
        Dictionary<int, List<int>> links = files.HardLinks();
        var pending = new Dictionary<List<int>, List<int>>();
        while (true) {
            token.ThrowIfCancellationRequested();
            long offset = archive.Position;
            archive.ChargeWork(StrippedHeaderLength);
            archive.Fill(header, MagicLength, token);
            if (!IsStripped(header)) {
                // The trailer is an ordinary cpio record, checked like the end of any cpio archive.
                archive.Position = offset;
                int listed = archive.Entries.Count;
                CpioArchiveDirectory.Read(archive, token);
                if (archive.Entries.Count != listed) throw archive.Corrupt(offset, "only stripped records before the cpio trailer");
                break;
            }
            archive.Position = offset;
            archive.Fill(header, header.Length, token);
            long number = archive.Number(header, MagicLength, 8, 16, offset + MagicLength);
            if (number >= files.Paths.Length) throw archive.Corrupt(offset + MagicLength, "the index of a file in the RPM header");
            int file = (int)number;
            Claim(files, seen, file);
            Align(archive, header, token);

            ArchiveEntryKind kind = files.Kind(file);
            string name = files.Paths[file].StartsWith("/", StringComparison.Ordinal) ? "." + files.Paths[file] : files.Paths[file];
            string? target = kind == ArchiveEntryKind.SymbolicLink ? files.LinkTarget(file) : null;
            // Of files that share an inode, the last record in the payload carries the content, as in other SVR4 cpio archives.
            List<int>? group = links.TryGetValue(file, out List<int>? found) ? found : null;
            List<int>? ordinals = null;
            if (group != null && !pending.TryGetValue(group, out ordinals)) pending.Add(group, ordinals = new List<int>());
            ordinals?.Add(archive.Entries.Count);
            bool holdsContent = group == null || ordinals!.Count == group.Count;
            long stored = kind is ArchiveEntryKind.File or ArchiveEntryKind.SymbolicLink && holdsContent ? files.Size(file) : 0;
            long data = archive.Position;
            archive.CheckSpan(data, stored);
            long length = kind == ArchiveEntryKind.File ? stored : 0;
            archive.Add(name, data, length, kind, files.Time(file), files.Mode(file), linkTarget: target);
            Describe(archive, files, archive.Entries.Count - 1, file, name, kind, length, target);
            if (group != null && holdsContent) {
                foreach (int ordinal in ordinals!) {
                    if (ordinal == archive.Entries.Count - 1) continue;
                    ArchiveEntry link = archive.Entries[ordinal];
                    Describe(archive, files, ordinal, files.Find(link.RawName)!.Value, link.RawName, ArchiveEntryKind.HardLink, 0, name);
                }
                pending.Remove(group);
            }
            archive.Position = data + stored;
            Align(archive, header, token);
        }
        if (pending.Count != 0) throw ArchiveCorruption.Create("The RPM payload lacks the content of a file with several names.");
    }

    private static void Claim(RpmFileTable files, bool[] seen, int file) {
        if (seen[file]) throw ArchiveCorruption.Create("The RPM payload holds " + files.Paths[file] + " more than once.");
        seen[file] = true;
    }

    private static void Align(PackageArchiveIndex archive, byte[] buffer, CancellationToken token) {
        int padding = (int)((4 - archive.Position % 4) % 4);
        if (padding == 0) return;
        long offset = archive.Position;
        archive.Fill(buffer, padding, token);
        for (int i = 0; i < padding; i++) if (buffer[i] != 0) throw archive.Corrupt(offset + i, "zero cpio padding");
    }

    private static void Describe(PackageArchiveIndex archive, RpmFileTable files, int ordinal, int file, string name,
        ArchiveEntryKind kind, long length, string? target) {
        ArchiveEntry entry = PackageArchiveIndex.CreateEntry(ordinal, name, length, kind, files.Time(file), files.Mode(file), target,
            compressedLength: null);
        entry.Owner = files.Owner(file);
        if (kind == ArchiveEntryKind.Special) entry.UnixDeviceNumber = files.SpecialDevice(file);
        archive.SetMember(entry, kind == ArchiveEntryKind.File ? files.Digest(file) : null);
    }
}
