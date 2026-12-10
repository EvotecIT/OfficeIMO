using System.IO.Compression;
using System.Security.Cryptography;

namespace OfficeIMO.Archives.Qualification;

internal static class Zip64WriterEvidence {
    private const long PayloadLength = (1L << 32) + 123;
    private const string PayloadSha256 = "7CBC2F852667C46E11794FD84B3F3E9E11D4C72620DCB2F11D487B7CAA419834";

    internal static int Run(string[] args) {
        if (args.Length != 1) throw new ArgumentException("Expected one task-owned directory for the two ZIP64 files.");
        Directory.CreateDirectory(args[0]);
        Verify("zip64-staged.zip", useDescriptors: false);
        Verify("zip64-descriptor.zip", useDescriptors: true);
        return 0;

        void Verify(string name, bool useDescriptors) {
            string path = Path.Combine(args[0], name);
            using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write)) {
                using ArchiveWriter writer = ArchiveWriter.Create(output, ArchiveFormat.Zip,
                    new ZipArchiveWriterOptions { UseDataDescriptors = useDescriptors });
                writer.Add(ArchiveWriteEntry.File("large.bin", () => new ProbePayload()));
            }
            using var archive = ZipFile.OpenRead(path);
            ZipArchiveEntry entry = archive.Entries.Single();
            using Stream content = entry.Open();
            string memberHash = Convert.ToHexString(SHA256.HashData(content));
            if (entry.FullName != "large.bin" || entry.Length != PayloadLength || memberHash != PayloadSha256)
                throw new InvalidDataException("Platform ZIP reader returned unexpected member bytes from " + name);
            using var persisted = File.OpenRead(path);
            string archiveHash = Convert.ToHexString(SHA256.HashData(persisted));
            Console.WriteLine($"{name} {persisted.Length} {archiveHash} {entry.Length} {memberHash}");
        }
    }

    private sealed class ProbePayload : Stream {
        public override bool CanRead => true;
        public override bool CanSeek => true;
        public override bool CanWrite => false;
        public override long Length => PayloadLength;
        public override long Position { get; set; }

        public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

        public override int Read(Span<byte> buffer) {
            int count = (int)Math.Min(buffer.Length, Length - Position);
            if (count <= 0) return 0;
            buffer[..count].Clear();
            if (Position == 0) buffer[0] = 0x4f;
            if (Position + count == Length) buffer[count - 1] = 0x49;
            Position += count;
            return count;
        }

        public override long Seek(long offset, SeekOrigin origin) {
            long start = origin switch {
                SeekOrigin.Begin => 0,
                SeekOrigin.Current => Position,
                SeekOrigin.End => Length,
                _ => throw new ArgumentOutOfRangeException(nameof(origin))
            };
            Position = checked(start + offset);
            if (Position < 0) throw new IOException("Cannot seek before the input.");
            return Position;
        }

        public override void Flush() { }
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
