using System.Buffers.Binary;
using static OfficeIMO.Archives.Iso9660Wire;

namespace OfficeIMO.Archives;

/// <summary>Validates descriptor, directory and payload geometry before publishing a stored member index.</summary>
internal sealed partial class Iso9660ArchiveDirectory {
    private readonly PackageArchiveIndex _index;
    private readonly CancellationToken _token;
    private readonly SortedSet<Allocation> _allocations = new(Comparer<Allocation>.Create((a, b) => a.Start.CompareTo(b.Start)));
    private readonly Dictionary<long, IReadOnlyList<(long Offset, long Length)>> _fileGeometries = new();
    private long _volumeLength;
    private int _blockSize;
    private int _view;

    private Iso9660ArchiveDirectory(PackageArchiveIndex index, CancellationToken token) {
        _index = index; _token = token;
    }

    internal static void Read(PackageArchiveIndex index, CancellationToken token) =>
        new Iso9660ArchiveDirectory(index, token).Read();

    private void Read() {
        var descriptors = ReadDescriptors();
        var primary = ReadTree(descriptors[0]);
        Tree? joliet = null;
        foreach (var descriptor in descriptors.Skip(1)) {
            _view++;
            joliet = ReadTree(descriptor);
        }
        Publish(primary, joliet);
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
            if (type == 1) {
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

    private void RegisterFileExtents(Member member, long offset) {
        if (member.Extents.Count == 0) return;
        long start = member.Extents[0].Offset;
        if (_fileGeometries.TryGetValue(start, out var geometry)) {
            // Compare a shared file's ordered section lists once, before registering its individual allocations.
            if (!geometry.SequenceEqual(member.Extents))
                throw Corrupt(offset, "identical section lists for files sharing an extent start");
        } else {
            geometry = member.Extents;
            _fileGeometries.Add(start, geometry);
        }
        var identity = new FileIdentity(geometry, member.Attributes);
        var starts = new HashSet<long>();
        foreach (var extent in geometry) {
            _token.ThrowIfCancellationRequested();
            if (!starts.Add(extent.Offset)) throw Corrupt(offset, "distinct sections within one multi-extent file");
            Allocate(extent.Offset, RoundUp(extent.Length, _blockSize), offset, identity);
        }
    }

    private void Allocate(long start, long length, long source, FileIdentity? file = null) {
        if (start > _volumeLength || length > _volumeLength - start)
            throw Corrupt(source, "an extent wholly within the declared image");
        if (length == 0) return;
        var item = new Allocation(start, start + length);
        Allocation? prior = _allocations.GetViewBetween(Allocation.Minimum, item).Max;
        if (prior != null && prior.End > start) {
            if (file != null && prior.HasFile && prior.Start == start && prior.End == item.End && prior.AcceptAlias(file, _view)) return;
            throw Corrupt(source, "a non-overlapping extent without a directory or SUSP continuation loop");
        }
        Allocation? next = _allocations.GetViewBetween(item, Allocation.Maximum).Min;
        if (next != null && next.Start < item.End) throw Corrupt(source, "a non-overlapping extent");
        if (file != null) item.AcceptAlias(file, _view);
        _allocations.Add(item);
    }

    private sealed class Allocation {
        internal static readonly Allocation Minimum = new(0, 0);
        internal static readonly Allocation Maximum = new(long.MaxValue, long.MaxValue);
        private Dictionary<int, (FileIdentity Identity, int References)>? _files;
        internal Allocation(long start, long end) { Start = start; End = end; }
        internal long Start { get; }
        internal long End { get; }

        internal bool AcceptAlias(FileIdentity file, int view) {
            if (_files == null) {
                // A new file allocation has no owner yet. Metadata never calls this method.
                _files = new Dictionary<int, (FileIdentity, int)> { [view] = (file, 1) };
                return true;
            }
            var original = _files.Values.First();
            if (_files.TryGetValue(view, out var own)) {
                if (!own.Identity.IsHardLink(file) &&
                    (view == 0 || own.References >= original.References || !ReferenceEquals(own.Identity.Extents, file.Extents)))
                    return false;
                _files[view] = (own.Identity, own.References + 1);
            } else {
                if (!ReferenceEquals(original.Identity.Extents, file.Extents)) return false;
                _files.Add(view, (file, 1));
            }
            return true;
        }

        internal bool HasFile => _files != null;
    }

    private sealed class FileIdentity {
        internal FileIdentity(IReadOnlyList<(long Offset, long Length)> extents, Iso9660RockRidge? rr) {
            Extents = extents; RockRidge = rr;
        }

        internal IReadOnlyList<(long Offset, long Length)> Extents { get; }
        private Iso9660RockRidge? RockRidge { get; }

        internal bool IsHardLink(FileIdentity other) => RockRidge?.Links > 1 && other.RockRidge?.Links == RockRidge.Links &&
            RockRidge.Serial == other.RockRidge.Serial && ReferenceEquals(Extents, other.Extents);
    }
}
