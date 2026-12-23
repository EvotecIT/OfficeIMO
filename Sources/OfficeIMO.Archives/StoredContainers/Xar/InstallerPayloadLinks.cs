namespace OfficeIMO.Archives.Xar;

/// <summary>Settles the records of an installer payload that share an inode. The macOS packaging tools store extended attributes
/// as a "._name" file next to "name" with the same inode, and repeat the content of a file for each of its hard links.</summary>
internal static class InstallerPayloadLinks {
    private static readonly byte[] AppleDoubleMagic = { 0, 5, 0x16, 7 };

    /// <summary>Marks attribute files as associated data, and leaves in every group only records with the same content.</summary>
    internal static void Resolve(PackageArchiveIndex archive, int first, IEnumerable<List<int>> groups, CancellationToken token) {
        MarkAttributeFiles(archive, first, token);
        foreach (List<int> group in groups) {
            group.RemoveAll(ordinal => archive.Entries[ordinal].IsAssociatedFile);
            if (group.Count < 2) continue;
            // An SVR4 record without data takes that of its group.
            int source = group.Find(ordinal => archive.Entries[ordinal].Length != 0);
            group.RemoveAll(ordinal => ordinal != source && archive.Entries[ordinal].Length != 0 && !SameContent(archive, source, ordinal, token));
        }
    }

    private static void MarkAttributeFiles(PackageArchiveIndex archive, int first, CancellationToken token) {
        var candidates = new List<(int Ordinal, string Owner)>();
        for (int ordinal = first; ordinal < archive.Entries.Count; ordinal++) {
            ArchiveEntry entry = archive.Entries[ordinal];
            int name = entry.RawName.LastIndexOf('/') + 1;
            if (entry.Kind == ArchiveEntryKind.File && entry.Length >= AppleDoubleMagic.Length
                && string.CompareOrdinal(entry.RawName, name, "._", 0, 2) == 0)
                candidates.Add((ordinal, entry.RawName.Remove(name, 2)));
        }
        if (candidates.Count == 0) return;
        archive.ChargeMetadata(64L * (archive.Entries.Count - first));
        var names = new HashSet<string>(archive.Entries.Skip(first).Select(entry => entry.RawName), StringComparer.Ordinal);
        var magic = new byte[AppleDoubleMagic.Length];
        foreach (var (ordinal, owner) in candidates) {
            token.ThrowIfCancellationRequested();
            if (!names.Contains(owner)) continue;
            archive.ChargeWork(magic.Length);
            archive.Position = archive.PayloadOffset(ordinal);
            archive.Fill(magic, magic.Length, token);
            if (magic.AsSpan().SequenceEqual(AppleDoubleMagic)) archive.Entries[ordinal].IsAssociatedFile = true;
        }
    }

    private static bool SameContent(PackageArchiveIndex archive, int left, int right, CancellationToken token) {
        long length = archive.Entries[left].Length;
        if (archive.Entries[right].Length != length) return false;
        archive.ChargeWork(length);
        archive.ChargeWork(length);
        IReadOnlyList<(long Offset, long Length)> leftExtents = archive.Extents(left), rightExtents = archive.Extents(right);
        // Records are split at the same places, so only a different file has other extents.
        if (!leftExtents.Select(extent => extent.Length).SequenceEqual(rightExtents.Select(extent => extent.Length))) return false;
        byte[] first = new byte[(int)Math.Min(length, 81920)], second = new byte[first.Length];
        for (int extent = 0; extent < leftExtents.Count; extent++) {
            for (long done = 0; done < leftExtents[extent].Length;) {
                int count = (int)Math.Min(first.Length, leftExtents[extent].Length - done);
                archive.Position = leftExtents[extent].Offset + done;
                archive.Fill(first, count, token);
                archive.Position = rightExtents[extent].Offset + done;
                archive.Fill(second, count, token);
                if (!first.AsSpan(0, count).SequenceEqual(second.AsSpan(0, count))) return false;
                done += count;
            }
        }
        return true;
    }
}
