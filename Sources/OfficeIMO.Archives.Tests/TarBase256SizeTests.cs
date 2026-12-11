using System.Text;
using System.Text.Json;

namespace OfficeIMO.Archives.Tests;

/// <summary>Archives from GNU tar, bsdtar and CPython whose 8 GiB + 12,345-byte member needs a base-256 size field.
/// The fixtures keep only the bytes around the member's zeros; each archive is rebuilt here as a virtual stream.</summary>
public sealed class TarBase256SizeTests {
    private const long Size = 8L * 1024 * 1024 * 1024 + 12345;
    private static readonly byte[] Marker = Encoding.ASCII.GetBytes("end of the large member\n");
    private static readonly string Root = Path.Combine(AppContext.BaseDirectory, "Fixtures", "IndependentTarBase256");

    public static TheoryData<string> Producers() {
        var data = new TheoryData<string>();
        foreach (JsonElement fixture in Manifest().GetProperty("fixtures").EnumerateArray()) data.Add(fixture.GetProperty("name").GetString()!);
        return data;
    }

    [Theory]
    [MemberData(nameof(Producers))]
    public void ReaderListsAndReadsAMemberWhoseSizeIsBase256(string producer) {
        JsonElement fixture = Manifest().GetProperty("fixtures").EnumerateArray()
            .Single(item => item.GetProperty("name").GetString() == producer);
        string parts = fixture.GetProperty("parts").GetString()!;
        using var archive = new ZeroGapStream(File.ReadAllBytes(Path.Combine(Root, parts + ".prefix")),
            fixture.GetProperty("zeroBytes").GetInt64(), File.ReadAllBytes(Path.Combine(Root, parts + ".suffix")));
        Assert.Equal(fixture.GetProperty("length").GetInt64(), archive.Length);

        var options = new ArchiveReaderOptions {
            MaxInputBytes = long.MaxValue, MaxEntryBytes = long.MaxValue, MaxExpandedBytes = long.MaxValue,
            MaxDecompressionWorkBytes = long.MaxValue
        };
        // The internal constructor reads the stream in place; the public Open would first copy 8 GiB into a snapshot.
        using var reader = new ArchiveReader(archive, ArchiveReader.CreateLimits(options), options.MaxDirectoryRecords,
            CancellationToken.None, ArchiveFormatKind.Tar);
        ArchiveEntry entry = Assert.Single(reader.Entries);
        Assert.Equal("large.bin", entry.Path);
        Assert.Equal(Size, entry.Length);
        Assert.Equal(DateTimeOffset.FromUnixTimeSeconds(1704164645), entry.LastWriteTime);

        using Stream content = reader.OpenRead(0);
        Assert.Equal(Size, content.Length);
        content.Position = Size - Marker.Length;
        Assert.Equal(Marker, Read(content, Marker.Length + 1));
        // Past 4 GiB and 8 GiB, where 32-bit offsets would wrap.
        foreach (long position in new[] { 4L * 1024 * 1024 * 1024 + 7, 8L * 1024 * 1024 * 1024 }) {
            content.Position = position;
            Assert.Equal(new byte[16], Read(content, 16));
        }
    }

    private static JsonElement Manifest() =>
        JsonDocument.Parse(File.ReadAllBytes(Path.Combine(Root, "manifest.json"))).RootElement;

    private static byte[] Read(Stream stream, int count) {
        var buffer = new byte[count];
        int total = 0, read;
        while (total < count && (read = stream.Read(buffer, total, count - total)) > 0) total += read;
        return buffer.AsSpan(0, total).ToArray();
    }

    /// <summary>A read-only, seekable stream of <c>prefix</c>, then <c>zeros</c> zero bytes, then <c>suffix</c>.</summary>
    private sealed class ZeroGapStream : Stream {
        private readonly byte[] _prefix, _suffix;
        private readonly long _zeros;
        private long _position;

        internal ZeroGapStream(byte[] prefix, long zeros, byte[] suffix) {
            _prefix = prefix; _zeros = zeros; _suffix = suffix;
        }

        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => _prefix.Length + _zeros + _suffix.Length;
        public override long Position { get => _position; set => _position = value; }

        public override int Read(byte[] buffer, int offset, int count) {
            if (_position >= Length) return 0;
            long suffixStart = _prefix.Length + _zeros;
            int take;
            if (_position < _prefix.Length) {
                take = (int)Math.Min(count, _prefix.Length - _position);
                Buffer.BlockCopy(_prefix, (int)_position, buffer, offset, take);
            } else if (_position < suffixStart) {
                take = (int)Math.Min(count, suffixStart - _position);
                Array.Clear(buffer, offset, take);
            } else {
                take = (int)Math.Min(count, Length - _position);
                Buffer.BlockCopy(_suffix, (int)(_position - suffixStart), buffer, offset, take);
            }
            _position += take;
            return take;
        }

        public override long Seek(long offset, SeekOrigin origin) => _position = origin switch {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            _ => Length + offset
        };

        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
