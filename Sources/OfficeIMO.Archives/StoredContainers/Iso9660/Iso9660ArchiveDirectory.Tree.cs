using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

internal sealed partial class Iso9660ArchiveDirectory {
    private sealed class Tree {
        internal Tree(Iso9660Susp? susp) => Susp = susp;
        internal Iso9660Susp? Susp { get; }
        internal Dictionary<uint, Directory> Directories { get; } = new();
        internal Directory Root { get; set; } = null!;
        internal int MemberCount;
    }

    private sealed class Directory {
        internal Directory(Iso9660DirectoryRecord reference, uint parent) {
            Reference = reference; Parent = parent;
        }
        internal Iso9660DirectoryRecord Reference { get; }
        internal uint Parent { get; }
        internal Iso9660DirectoryRecord Dot { get; set; } = null!;
        internal Iso9660DirectoryRecord DotDot { get; set; } = null!;
        internal List<Member> Members { get; } = new();
    }

    private sealed class Member {
        internal Member(Iso9660DirectoryRecord record) => Record = record;
        internal Iso9660DirectoryRecord Record { get; }
        internal Iso9660RockRidge? Attributes { get; set; }
        internal List<(long Offset, long Length)> Extents { get; } = new();
        internal long Length { get; set; }
    }

    private Tree ReadTree(Descriptor descriptor) {
        Dictionary<uint, PathRecord> paths = ReadPathTables(descriptor);
        var tree = new Tree(new Iso9660Susp(_index.PathLength, ReadContinuation));
        tree.Root = new Directory(descriptor.Root, descriptor.Root.Block);
        tree.Directories.Add(descriptor.Root.Block, tree.Root);
        var pending = new Queue<Directory>();
        pending.Enqueue(tree.Root);
        var sector = new byte[Sector];
        while (pending.Count != 0) {
            _token.ThrowIfCancellationRequested();
            Directory directory = pending.Dequeue();
            ReadDirectory(directory, tree, descriptor.Joliet, sector);
            foreach (Member member in directory.Members) {
                Iso9660DirectoryRecord child = member.Record;
                if (!child.IsDirectory) continue;
                if (!paths.TryGetValue(child.Block, out PathRecord? row) ||
                    row.Name != child.Identifier || row.ParentBlock != directory.Reference.Block || tree.Directories.ContainsKey(child.Block))
                    throw Corrupt(child.Offset, "a distinct child directory matching its path table parent, name and extent");
                var next = new Directory(child, directory.Reference.Block);
                tree.Directories.Add(child.Block, next);
                pending.Enqueue(next);
            }
        }
        if (paths.Count != tree.Directories.Count) throw Corrupt(descriptor.Root.Offset, "every path-table directory reachable from the root");
        return tree;
    }

    private void ReadDirectory(Directory directory, Tree tree, bool joliet, byte[] sector) {
        Iso9660DirectoryRecord reference = directory.Reference;
        long start = At(reference.Block);
        if (reference.Length == 0 || reference.Length % Sector != 0 || start % Sector != 0)
            throw Corrupt(reference.Offset, "a sector-aligned, nonempty directory extent of complete sectors");
        Allocate(start, reference.Length, reference.Offset);
        var identifiers = new HashSet<(string Name, bool Associated)>();
        Member? chain = null;
        int special = 0;
        for (long offset = start; offset < start + reference.Length; offset += Sector) {
            Fill(offset, sector, Sector);
            for (int position = 0; position < Sector;) {
                int length = sector[position];
                if (length == 0) {
                    if (!AllZero(sector.AsSpan(position))) throw Corrupt(offset + position, "zero directory sector padding");
                    break;
                }
                if (length > Sector - position) throw Corrupt(offset + position, "a directory record within one sector");
                ReadOnlySpan<byte> bytes = sector.AsSpan(position, length);
                var record = Iso9660DirectoryRecord.Parse(bytes, offset + position, joliet, out int systemUse);
                if (special < 2) {
                    if (offset != start) throw Corrupt(record.Offset, "dot and dot-dot records in the first directory sector");
                    ReadDot(directory, tree, special++, record, bytes.Slice(systemUse), record.Offset + systemUse);
                } else {
                    if (record.Identifier is "." or "..") throw Corrupt(record.Offset, "dot records only at the start of the directory");
                    record.RockRidge = tree.Susp?.Read(bytes.Slice(systemUse), record.Offset + systemUse, record.Identifier);
                    chain = ReadMember(directory, tree, record, chain, identifiers);
                }
                position += length;
            }
        }
        if (special != 2 || chain != null)
            throw Corrupt(start + reference.Length, "dot records and a completed multi-extent file chain");
    }

    private static void ReadDot(Directory directory, Tree tree, int index, Iso9660DirectoryRecord record,
        ReadOnlySpan<byte> systemUse, long systemOffset) {
        bool dot = index == 0;
        if (!record.IsDirectory || record.Identifier != (dot ? "." : "..") ||
            record.Block != (dot ? directory.Reference.Block : directory.Parent))
            throw Corrupt(record.Offset, "the current and physical parent directory records");
        if (dot) {
            if (record.Length != directory.Reference.Length)
                throw Corrupt(record.Offset + 10, "a dot record matching the referenced directory size");
            directory.Dot = record;
            if (directory == tree.Root) tree.Susp?.Discover(systemUse, systemOffset);
        } else {
            if (record.Length != tree.Directories[directory.Parent].Reference.Length)
                throw Corrupt(record.Offset + 10, "a dot-dot record matching the physical parent directory size");
            directory.DotDot = record;
        }
        if (directory != tree.Root || !dot) record.RockRidge = tree.Susp?.Read(systemUse, systemOffset, record.Identifier);
        if (record.RockRidge is { } rr && (rr.Child.HasValue || rr.Relocated || dot && rr.Parent.HasValue))
            throw Corrupt(record.Offset, "relocation attributes on their corresponding directory references");
    }

    private Member? ReadMember(Directory directory, Tree tree, Iso9660DirectoryRecord record, Member? chain,
        HashSet<(string Name, bool Associated)> identifiers) {
        var rr = record.RockRidge;
        if (rr != null && (rr.Parent.HasValue || rr.Relocated && !record.IsDirectory || rr.Child.HasValue && record.IsDirectory))
            throw Corrupt(record.Offset, "Rock Ridge CL, PL and RE on their corresponding records");
        if (chain == null) {
            if (!identifiers.Add((record.Identifier, record.IsAssociated)))
                throw Corrupt(record.Offset, "one directory record or extent chain per identifier and associated flag");
            ArchiveLimits.Check(++tree.MemberCount, _index.EntryLimit, nameof(ArchiveInspectionOptions.MaxEntryCount));
            _index.ChargeMetadata(192 + 2L * (record.Identifier.Length + (rr?.Name?.Length ?? 0) + (rr?.Link?.Length ?? 0)));
            chain = new Member(record);
            directory.Members.Add(chain);
        } else if (chain.Record.Identifier != record.Identifier || (chain.Record.Flags & 127) != (record.Flags & 127)) {
            throw Corrupt(record.Offset, "the next section of the same file with matching flags");
        }
        if (record.IsDirectory) {
            chain.Attributes = rr;
            return null;
        }
        if (rr?.Child != null && (record.HasNext || !ReferenceEquals(chain.Record, record)))
            throw Corrupt(record.Offset, "a single record for the relocated directory placeholder");
        // A zero-size ISO record has no allocation. Some producers use an unrelated extent number there.
        if (record.Length > 0) {
            _index.ChargeMetadata(32);
            long start = At(record.Block);
            if (start > _volumeLength || RoundUp(record.Length, _blockSize) > _volumeLength - start)
                throw Corrupt(record.Offset + 2, "an in-bounds file section");
            chain.Extents.Add((start, record.Length));
            chain.Length += record.Length;
        }
        if (record.HasNext) return chain;
        chain.Attributes = rr;
        RegisterFileExtents(chain, record.Offset);
        return null;
    }
}
