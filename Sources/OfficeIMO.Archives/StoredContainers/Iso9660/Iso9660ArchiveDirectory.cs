using System.Buffers.Binary;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>Validates descriptor, directory and payload geometry before publishing a stored member index.</summary>
internal sealed partial class Iso9660ArchiveDirectory {
    private readonly PackageArchiveIndex _index;
    private readonly CancellationToken _token;
    private readonly SortedSet<Allocation> _allocations = new(Comparer<Allocation>.Create(Allocation.Compare));
    private readonly Dictionary<long, Allocation> _fileSections = new();
    private long _volumeLength;
    private long _descriptorEnd;
    private uint? _bootCatalog;
    private int _blockSize;

    private Iso9660ArchiveDirectory(PackageArchiveIndex index, CancellationToken token) {
        _index = index; _token = token;
    }

    internal static void Read(PackageArchiveIndex index, CancellationToken token) =>
        new Iso9660ArchiveDirectory(index, token).Read();

    private void Read() {
        var identifier = new byte[6];
        Fill(FirstDescriptor, identifier, identifier.Length);
        bool iso = HasIdentifier(identifier.AsSpan(1));
        List<Descriptor>? descriptors = iso ? ReadDescriptors() : null;
        // UDF carries full Unicode names and members above 4 GiB, so it takes precedence in a hybrid image. A UDF layout
        // this reader does not support leaves a hybrid image on its ISO 9660 tree.
        if (UdfArchiveDirectory.Recognizes(_index, iso ? _descriptorEnd : FirstDescriptor, _token)) {
            try {
                foreach (var (entry, extents) in UdfArchiveDirectory.Read(_index, _token)) _index.AddIsoMember(entry, extents);
                descriptors = null;
            } catch (NotSupportedException) when (iso) {
            }
        } else if (!iso) {
            throw Corrupt(FirstDescriptor + 1, "the CD001 volume descriptor identifier");
        }
        if (descriptors != null) {
            var primary = ReadTree(descriptors[0]);
            Tree? joliet = null;
            foreach (var descriptor in descriptors.Skip(1)) {
                joliet = ReadTree(descriptor);
            }
            Publish(primary, joliet);
        }
        if (_bootCatalog is uint catalog) Iso9660BootCatalog.Publish(_index, catalog, _token);
    }

    private List<Descriptor> ReadDescriptors() {
        var sector = new byte[Sector];
        Descriptor? primary = null;
        var joliet = new SortedDictionary<int, Descriptor>();
        long offset = FirstDescriptor;
        for (;; offset += Sector) {
            Fill(offset, sector, Sector);
            if (!HasIdentifier(sector.AsSpan(1))) throw Corrupt(offset + 1, "the CD001 volume descriptor identifier");
            int type = sector[0];
            if (sector[6] != 1 && !(type == 2 && sector[6] == 2)) throw Corrupt(offset + 6, "volume descriptor version 1");
            if (type == 255) break;
            if (type == 0 && sector.AsSpan(7, 23).SequenceEqual("EL TORITO SPECIFICATION"u8)) {
                if (_bootCatalog.HasValue) throw Corrupt(offset, "one El Torito boot record");
                _bootCatalog = BinaryPrimitives.ReadUInt32LittleEndian(sector.AsSpan(71));
            } else if (type == 1) {
                Descriptor descriptor = ParseDescriptor(sector, offset, false);
                if (primary != null && primary != descriptor) throw Corrupt(offset, "matching primary volume descriptors");
                primary = descriptor;
            } else if (type == 2 && sector[88] == '%' && sector[89] == '/' && sector[90] is (byte)'@' or (byte)'C' or (byte)'E') {
                if (sector[6] != 1 || (sector[7] & 1) != 0) throw Corrupt(offset + 6, "a version 1 Joliet supplementary descriptor");
                Descriptor descriptor = ParseDescriptor(sector, offset, true);
                if (joliet.TryGetValue(sector[90], out Descriptor? prior) && prior != descriptor)
                    throw Corrupt(offset, "matching supplementary descriptors at the same Joliet level");
                joliet[sector[90]] = descriptor;
            }
        }
        if (primary is not Descriptor pvd) throw Corrupt(offset, "a primary volume descriptor before the terminator");
        _blockSize = pvd.BlockSize;
        _volumeLength = (long)pvd.Blocks * _blockSize;
        if (_volumeLength > _index.Length || _volumeLength < offset + Sector)
            throw Corrupt(pvd.Root.Offset - 76, "a declared volume containing the descriptor set within the image");
        Allocate(0, offset + Sector, offset);
        _descriptorEnd = offset + Sector;
        var descriptors = new List<Descriptor> { pvd };
        foreach (Descriptor descriptor in joliet.Values) {
            if (descriptor.Blocks != pvd.Blocks || descriptor.BlockSize != pvd.BlockSize)
                throw Corrupt(descriptor.Root.Offset - 76, "Joliet volume geometry matching the primary descriptor");
            descriptors.Add(descriptor);
        }
        return descriptors;
    }

    private static Descriptor ParseDescriptor(ReadOnlySpan<byte> bytes, long offset, bool joliet) {
        if (Both16(bytes.Slice(120), offset + 120) != 1 || Both16(bytes.Slice(124), offset + 124) != 1)
            throw new NotSupportedException("ISO 9660 volume sets are unsupported.");
        int block = Both16(bytes.Slice(128), offset + 128);
        if (block is not (512 or 1024 or Sector)) throw Corrupt(offset + 128, "a 512-, 1024- or 2048-byte logical block");
        if (bytes[881] != 1) throw Corrupt(offset + 881, "file structure version 1");
        var root = Iso9660DirectoryRecord.Parse(bytes.Slice(156, 34), offset + 156, joliet, out _);
        if (!root.IsDirectory || root.Identifier != ".") throw Corrupt(offset + 156, "the root directory record");
        return new Descriptor(Both32(bytes.Slice(80), offset + 80), block, Both32(bytes.Slice(132), offset + 132),
            BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(140)), BinaryPrimitives.ReadUInt32LittleEndian(bytes.Slice(144)),
            BinaryPrimitives.ReadUInt32BigEndian(bytes.Slice(148)), BinaryPrimitives.ReadUInt32BigEndian(bytes.Slice(152)), root, joliet);
    }

    private sealed record Descriptor(uint Blocks, int BlockSize, uint PathSize, uint TypeL, uint OptionalL,
        uint TypeM, uint OptionalM, Iso9660DirectoryRecord Root, bool Joliet) {
        public bool Equals(Descriptor? other) => other != null && Blocks == other.Blocks && BlockSize == other.BlockSize &&
            PathSize == other.PathSize && TypeL == other.TypeL && OptionalL == other.OptionalL &&
            TypeM == other.TypeM && OptionalM == other.OptionalM && Root.Block == other.Root.Block && Root.Length == other.Root.Length;
        public override int GetHashCode() => Root.Block.GetHashCode();
    }

    private long At(uint block) => (long)block * _blockSize;

    private void Fill(long offset, byte[] buffer, int length) {
        _index.ChargeMetadata(length);
        _index.ChargeWork(length);
        _index.Position = offset;
        _index.Fill(buffer, length, _token);
    }

    private (byte[] Bytes, long Offset) ReadContinuation(uint block, uint skip, uint length, long source) {
        if (skip >= _blockSize || length < 4) throw Corrupt(source, "a nonempty SUSP continuation starting within its logical block");
        long start = At(block) + skip;
        Allocate(start, length, source);
        if (length > int.MaxValue) throw Corrupt(source, "a representable SUSP continuation length");
        // Admit the declared length before reserving its buffer.
        _index.ChargeMetadata(length);
        _index.ChargeWork(length);
        var bytes = new byte[(int)length];
        _index.Position = start;
        _index.Fill(bytes, bytes.Length, _token);
        return (bytes, start);
    }

    // ECMA-119 lets files share sections and lets one file list a section more than once. Each member keeps its own
    // ordered section list for reads; the physical sections are registered once and may only be shared exactly.
    private void RegisterFileExtents(Member member, long offset) {
        foreach (var extent in member.Extents) {
            _token.ThrowIfCancellationRequested();
            Allocate(extent.Offset, RoundUp(extent.Length, _blockSize), offset, file: true);
        }
    }

    private void Allocate(long start, long length, long source, bool file = false) {
        if (start > _volumeLength || length > _volumeLength - start)
            throw Corrupt(source, "an extent wholly within the declared image");
        if (length == 0) return;
        var item = new Allocation(start, start + length, file);
        // The set holds disjoint ranges and treats overlapping ranges as equal, so Add finds any overlap in logarithmic time.
        if (_allocations.Add(item)) {
            if (file) _fileSections.Add(start, item);
            return;
        }
        if (file && _fileSections.TryGetValue(start, out Allocation? prior) && prior.End == item.End) return;
        throw Corrupt(source, "a non-overlapping extent without a directory or SUSP continuation loop");
    }

    private sealed class Allocation {
        internal Allocation(long start, long end, bool file) { Start = start; End = end; File = file; }
        internal long Start { get; }
        internal long End { get; }
        internal bool File { get; }

        internal static int Compare(Allocation left, Allocation right) =>
            left.End <= right.Start ? -1 : right.End <= left.Start ? 1 : 0;
    }
}
