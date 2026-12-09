using System.Buffers.Binary;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

internal sealed partial class Iso9660ArchiveDirectory {
    private sealed record PathRecord(string Name, uint Block, uint ParentBlock, int Depth);

    private Dictionary<uint, PathRecord> ReadPathTables(Descriptor descriptor) {
        long offset = descriptor.Root.Offset - 24;
        if (descriptor.PathSize < 10 || descriptor.TypeL == 0 || descriptor.TypeM == 0)
            throw Corrupt(offset, "mandatory type L and type M path tables");
        var first = ReadPathTable(descriptor, descriptor.TypeL, false, offset + 8, null);
        if (descriptor.OptionalL != 0) ReadPathTable(descriptor, descriptor.OptionalL, false, offset + 12, first);
        ReadPathTable(descriptor, descriptor.TypeM, true, offset + 16, first);
        if (descriptor.OptionalM != 0) ReadPathTable(descriptor, descriptor.OptionalM, true, offset + 20, first);
        return first.ToDictionary(row => row.Block);
    }

    private List<PathRecord> ReadPathTable(Descriptor descriptor, uint block, bool bigEndian, long source, List<PathRecord>? expected) {
        long start = At(block);
        Allocate(start, RoundUp(descriptor.PathSize, _blockSize), source);
        var table = new List<PathRecord>();
        var seen = new HashSet<uint>();
        var header = new byte[8];
        var name = new byte[256];
        long position = start, end = start + descriptor.PathSize;
        while (position < end) {
            if (end - position < 8) throw Corrupt(position, "a complete path table record");
            Fill(position, header, 8);
            int length = header[0], padded = length + (length & 1);
            if (length == 0 || end - position - 8 < padded || header[1] != 0)
                throw Corrupt(position, "a complete path table identifier without extended attributes");
            Fill(position + 8, name, padded);
            if (padded != length && name[length] != 0) throw Corrupt(position + 8 + length, "zero path table padding");
            uint target = bigEndian ? BinaryPrimitives.ReadUInt32BigEndian(header.AsSpan(2)) :
                BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(2));
            int parent = bigEndian ? BinaryPrimitives.ReadUInt16BigEndian(header.AsSpan(6)) :
                BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(6));
            if (!seen.Add(target) || At(target) < FirstDescriptor || At(target) % Sector != 0 || At(target) > _volumeLength - Sector)
                throw Corrupt(position + 2, "a distinct in-bounds directory extent in the path table");
            PathRecord row;
            if (table.Count == 0) {
                if (length != 1 || name[0] != 0 || parent != 1 || target != descriptor.Root.Block)
                    throw Corrupt(position, "a path table root matching its descriptor");
                row = new PathRecord(".", target, target, 0);
            } else {
                if (parent == 0 || parent > table.Count) throw Corrupt(position + 6, "an earlier parent in the path table");
                PathRecord parentRow = table[parent - 1];
                ArchiveLimits.Check(parentRow.Depth + 1L, _index.PathDepth, nameof(ArchiveInspectionOptions.MaxPathDepth));
                row = new PathRecord(Name(name.AsSpan(0, length), descriptor.Joliet, position + 8), target, parentRow.Block, parentRow.Depth + 1);
            }
            ArchiveLimits.Check(table.Count, _index.EntryLimit, nameof(ArchiveInspectionOptions.MaxEntryCount));
            _index.ChargeMetadata(96 + 2L * row.Name.Length);
            if (expected != null && (table.Count == expected.Count || expected[table.Count] != row))
                throw Corrupt(position, "matching path table occurrences");
            table.Add(row);
            position += 8 + padded;
        }
        if (expected != null && expected.Count != table.Count) throw Corrupt(position, "matching path table record counts");
        return table;
    }
}
