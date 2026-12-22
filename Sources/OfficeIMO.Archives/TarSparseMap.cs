using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives;

/// <summary>The per-member GNU sparse attributes. PAX 0.0 records offsets and lengths using repeated keys.</summary>
internal sealed class TarSparsePax {
    internal const string Prefix = "GNU.sparse.";
    internal const int MaximumRegions = 262144;
    internal const int MaxAttributes = 2 * MaximumRegions + 7;

    internal Dictionary<string, string> Fields { get; } = new(StringComparer.Ordinal);
    internal List<KeyValuePair<string, string>> Pairs { get; } = new();

    internal TarSparsePax(List<KeyValuePair<string, string>> records, CancellationToken token) {
        foreach (var pair in records) {
            token.ThrowIfCancellationRequested();
            Add(pair.Key, pair.Value);
        }
    }

    private void Add(string key, string value) {
        string field = key.Substring(Prefix.Length);
        switch (field) {
            case "offset":
            case "numbytes":
                ArchiveLimits.Check(Pairs.Count + 1L, 2L * MaximumRegions, "TAR sparse map fields");
                Pairs.Add(new KeyValuePair<string, string>(field, value));
                // Preserve repeated 0.0 pairs and track the effective PAX value for competing map checks.
                Fields[field] = value;
                return;
            case "size":
            case "numblocks":
            case "map":
            case "name":
            case "major":
            case "minor":
            case "realsize":
                if (Fields.ContainsKey(field)) throw ArchiveCorruption.Create("A GNU sparse PAX attribute is repeated: " + key);
                Fields.Add(field, value);
                return;
            default:
                throw new NotSupportedException("Unsupported GNU sparse PAX attribute: " + key);
        }
    }

    internal string Require(string field) => Fields.TryGetValue(field, out string? value) ? value
        : throw ArchiveCorruption.Create("A GNU sparse PAX member has no " + Prefix + field + " attribute.");

    internal bool HasActiveExtentFields => HasActiveField("offset") || HasActiveField("numbytes");

    internal bool HasActiveField(string field) => Fields.TryGetValue(field, out string? value) && value.Length != 0;
}

/// <summary>One validated logical layout and the boundary between the TAR body map and stored bytes.</summary>
internal sealed class TarSparseMap {
    private const int Block = 512;

    private TarSparseMap(long length, long mapBytes, long storedBytes, string? name, List<Region> regions) {
        Length = length; MapBytes = mapBytes; StoredBytes = storedBytes; Name = name; _regions = regions;
    }

    private readonly List<Region> _regions;
    internal long Length { get; }
    internal long MapBytes { get; }
    internal long StoredBytes { get; }
    internal string? Name { get; }

    internal static TarSparseMap Read(TarSparsePax attributes, Stream source, long dataOffset, long bodySize,
        ArchiveLimits limits, ref long metadata, CancellationToken token) {
        var regions = new List<Region>();
        var fields = attributes.Fields;
        string? name = null;
        long logicalSize, mapBytes = 0;
        if (attributes.HasActiveField("major") || attributes.HasActiveField("minor")) {
            string major = attributes.Require("major");
            string minor = attributes.Require("minor");
            if (major != "1" || minor != "0") throw new NotSupportedException("Unsupported GNU sparse PAX version.");
            if (attributes.HasActiveExtentFields || attributes.HasActiveField("map")
                || attributes.HasActiveField("numblocks") || attributes.HasActiveField("size"))
                throw ArchiveCorruption.Create("A GNU sparse PAX 1.0 header contains a second map.");
            name = attributes.Require("name");
            logicalSize = TarArchiveContent.ParseDecimal(attributes.Require("realsize"), "GNU sparse real size");
            var map = new BodyMapReader(source, dataOffset, bodySize, limits.Metadata, token);
            int count = CheckCount(map.Number(ref metadata));
            if (count > bodySize / 4) throw BadMap();
            for (int i = 0; i < count; i++) {
                long offset = map.Number(ref metadata);
                long length = map.Number(ref metadata);
                regions.Add(new Region(offset, length));
            }
            mapBytes = map.Finish();
        } else {
            if (attributes.HasActiveField("realsize")) throw BadMap();
            logicalSize = TarArchiveContent.ParseDecimal(attributes.Require("size"), "GNU sparse logical size");
            int count = CheckCount(TarArchiveContent.ParseDecimal(attributes.Require("numblocks"), "GNU sparse region count"));
            // A named 0.1 member may explicitly encode zero regions as an empty map.
            if (fields.TryGetValue("map", out string? map)
                && (map.Length != 0 || count == 0 && attributes.HasActiveField("name"))) {
                name = attributes.Require("name");
                if (attributes.HasActiveExtentFields || count > (map.Length + 1L) / 4) throw BadMap();
                int position = 0;
                for (int i = 0; i < count; i++) {
                    token.ThrowIfCancellationRequested();
                    long offset = MapNumber(map, ref position, final: false);
                    long length = MapNumber(map, ref position, final: i == count - 1);
                    regions.Add(new Region(offset, length));
                }
                if (position != map.Length) throw BadMap();
            } else {
                if (attributes.HasActiveField("name") || attributes.Pairs.Count != 2 * count) throw BadMap();
                for (int i = 0; i < attributes.Pairs.Count; i += 2) {
                    token.ThrowIfCancellationRequested();
                    var offset = attributes.Pairs[i];
                    var length = attributes.Pairs[i + 1];
                    if (offset.Key != "offset" || length.Key != "numbytes") throw BadMap();
                    regions.Add(new Region(TarArchiveContent.ParseDecimal(offset.Value, "GNU sparse offset"),
                        TarArchiveContent.ParseDecimal(length.Value, "GNU sparse region length")));
                }
            }
        }

        long stored = Validate(regions, logicalSize, bodySize - mapBytes, token);
        if (name?.Length == 0) throw ArchiveCorruption.Create("A GNU sparse PAX member has an empty name.");
        return new TarSparseMap(logicalSize, mapBytes, stored, name, regions);
    }

    /// <summary>Reads the map of an old GNU sparse member (type S): four regions in the header, then 21 more in each
    /// extension block that precedes the stored bytes. Moves <paramref name="dataOffset"/> past those blocks.</summary>
    internal static TarSparseMap ReadOldGnu(byte[] header, Stream source, ref long dataOffset, long bodySize, long length,
        ArchiveLimits limits, ref long metadata, CancellationToken token) {
        if (header[262] != ' ') throw new NotSupportedException("Type S TAR members are supported only in GNU headers.");
        var regions = new List<Region>();
        bool ended = false;
        AddOldGnu(header, 386, 4, regions, ref ended);
        bool extended = header[482] != 0;
        var block = new byte[Block];
        while (extended) {
            if (Block > length - dataOffset) throw BadMap();
            ArchiveLimits.Add(ref metadata, Block, limits.Metadata, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
            TarArchiveContent.ReadExactly(source, dataOffset, block, token);
            dataOffset += Block;
            AddOldGnu(block, 0, 21, regions, ref ended);
            extended = block[504] != 0;
        }
        long logicalSize = TarArchiveContent.ParseNumber(header, 483, 12, "GNU sparse real size");
        if (logicalSize < 0) throw BadMap();
        return new TarSparseMap(logicalSize, 0, Validate(regions, logicalSize, bodySize, token), null, regions);
    }

    private static void AddOldGnu(byte[] block, int start, int count, List<Region> regions, ref bool ended) {
        for (int offset = start; offset < start + count * 24; offset += 24) {
            // An empty length field ends the map.
            if (block[offset + 12] == 0) { ended = true; continue; }
            if (ended) throw BadMap();
            CheckCount(regions.Count + 1L);
            regions.Add(new Region(TarArchiveContent.ParseNumber(block, offset, 12, "GNU sparse offset"),
                TarArchiveContent.ParseNumber(block, offset + 12, 12, "GNU sparse region length")));
        }
    }

    private static long MapNumber(string map, ref int position, bool final) {
        int comma = map.IndexOf(',', position);
        if ((comma < 0) != final) throw BadMap();
        int end = final ? map.Length : comma;
        if (end - position is < 1 or > 19) throw BadMap();
        long value = TarArchiveContent.ParseDecimal(map.Substring(position, end - position), "GNU sparse map number");
        position = final ? end : end + 1;
        return value;
    }

    private static int CheckCount(long count) {
        ArchiveLimits.Check(count, TarSparsePax.MaximumRegions, "TAR sparse region count");
        return (int)count;
    }

    private static long Validate(List<Region> regions, long logical, long packed, CancellationToken token) {
        long end = 0, stored = 0;
        for (int i = 0; i < regions.Count; i++) {
            token.ThrowIfCancellationRequested();
            Region region = regions[i];
            if (region.Length < 0 || region.Offset < end || region.Offset > logical || region.Length > logical - region.Offset
                || region.Length > packed - stored) throw BadMap();
            if (region.Length == 0 && (i != regions.Count - 1 || region.Offset != logical)) throw BadMap();
            stored += region.Length;
            end = region.Offset + region.Length;
        }
        if (stored != packed) throw ArchiveCorruption.Create("The GNU sparse map does not match the stored TAR body size.");
        return stored;
    }

    internal Stream Open(Stream source, long bodyOffset, CancellationToken token) =>
        new SparsePayload(new SeekableReadWindowStream(source, bodyOffset + MapBytes, StoredBytes, cancellationToken: token),
            _regions, Length, token);

    private static OfficeInvalidFileException BadMap() => ArchiveCorruption.Create("A GNU sparse map is malformed.");

    private readonly struct Region {
        internal Region(long offset, long length) { Offset = offset; Length = length; }
        internal long Offset { get; }
        internal long Length { get; }
    }

    private sealed class BodyMapReader {
        private readonly Stream _source;
        private readonly long _bodySize, _metadataLimit;
        private readonly CancellationToken _token;
        private readonly byte[] _block = new byte[Block];
        private long _blocksRead;
        private int _position = Block;

        internal BodyMapReader(Stream source, long offset, long size, long metadataLimit, CancellationToken token) {
            _source = source; _bodySize = size; _metadataLimit = metadataLimit; _token = token;
            source.Position = offset;
        }

        internal long Number(ref long metadata) {
            long value = 0;
            int digits = 0;
            while (true) {
                if (_position == Block) {
                    _token.ThrowIfCancellationRequested();
                    if (Block > _bodySize - _blocksRead) throw BadMap();
                    ArchiveLimits.Add(ref metadata, Block, _metadataLimit, nameof(ArchiveExtractionOptions.MaxMetadataBytes));
                    TarArchiveContent.ReadExactly(_source, _block, _token);
                    _blocksRead += Block;
                    _position = 0;
                }
                byte next = _block[_position++];
                if (next == '\n' && digits != 0) return value;
                int digit = next - '0';
                if (digit is < 0 or > 9 || ++digits > 19 || value > (long.MaxValue - digit) / 10) throw BadMap();
                value = value * 10 + digit;
            }
        }

        internal long Finish() {
            for (int index = _position; index < _block.Length; index++) {
                if (_block[index] != 0) throw ArchiveCorruption.Create("The GNU sparse PAX map has nonzero padding.");
            }
            return _blocksRead;
        }
    }

    private sealed class SparsePayload : Stream {
        private readonly Stream _stored;
        private readonly IReadOnlyList<Region> _regions;
        private readonly CancellationToken _token;
        private readonly long _length;
        private long _position;
        private int _region;

        internal SparsePayload(Stream stored, IReadOnlyList<Region> regions, long length, CancellationToken token) {
            _stored = stored; _regions = regions; _length = length; _token = token;
        }

        public override int Read(byte[] buffer, int offset, int count) {
            ArgumentNullException.ThrowIfNull(buffer);
            if (offset < 0 || count < 0 || count > buffer.Length - offset) throw new ArgumentOutOfRangeException(nameof(count));
            _token.ThrowIfCancellationRequested();
            if (_position == _length || count == 0) return 0;
            if (_region == _regions.Count || _position < _regions[_region].Offset) {
                long gapEnd = _region == _regions.Count ? _length : _regions[_region].Offset;
                int zeros = (int)Math.Min(count, gapEnd - _position);
                Array.Clear(buffer, offset, zeros);
                _position += zeros;
                return zeros;
            }
            Region region = _regions[_region];
            int read = _stored.Read(buffer, offset, (int)Math.Min(count, region.Offset + region.Length - _position));
            if (read == 0) throw ArchiveCorruption.Create("The GNU sparse extent is truncated.");
            _position += read;
            if (_position == region.Offset + region.Length) _region++;
            return read;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => _length;
        public override long Position { get => _position; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing) _stored.Dispose();
            base.Dispose(disposing);
        }
    }
}
