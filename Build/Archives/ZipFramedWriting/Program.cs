using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using OfficeIMO.Archives;

if (args.Length == 0 || args.Skip(1).Any(argument => argument is not ("--zip64" or "--bzip2")))
    throw new ArgumentException("Supply an output directory, optionally --bzip2 and --zip64 for real 4 GiB members.");

string root = Path.GetFullPath(args[0]);
Directory.CreateDirectory(root);
ArchiveCompression method = args.Contains("--bzip2") ? ArchiveCompression.BZip2 : ArchiveCompression.Zstandard;
bool zip64 = args.Contains("--zip64");
byte[] content = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("Zstandard ZIP sample.\n", 5000)));
File.WriteAllBytes(Path.Combine(root, "expected.bin"), content);

foreach (bool descriptors in new[] { false, true }) {
    string route = descriptors ? "direct" : "staged";
    using (var output = new NonSeekableOutput(File.Create(Path.Combine(root, route + ".zip"))))
    using (ArchiveWriter zip = ArchiveWriter.Create(output, ArchiveFormat.Zip, new ZipArchiveWriterOptions {
        Compression = method,
        DataDescriptors = descriptors,
        LeaveOpen = true
    })) {
        zip.Add(ArchiveWriteEntry.Directory("docs"));
        zip.Add(ArchiveWriteEntry.File("docs/café.txt", content));
        zip.Add(ArchiveWriteEntry.File("deflate.bin", content, compression: ArchiveCompression.Deflate));
        zip.Add(ArchiveWriteEntry.File("store.bin", new byte[] { 1, 2, 3 }, compression: ArchiveCompression.Stored));
        zip.Add(ArchiveWriteEntry.File("known-empty.bin", Array.Empty<byte>()));
        zip.Add(ArchiveWriteEntry.File("unknown-empty.bin", () => new NonSeekableInput(Array.Empty<byte>())));
        zip.Add(ArchiveWriteEntry.File("streamed.bin", () => new NonSeekableInput(content)));
    }

    if (zip64) {
        using var output = new NonSeekableOutput(File.Create(Path.Combine(root, route + "-zip64.zip")));
        using ArchiveWriter zip = ArchiveWriter.Create(output, ArchiveFormat.Zip, new ZipArchiveWriterOptions {
            Compression = method,
            DataDescriptors = descriptors,
            LeaveOpen = true
        });
        using var limit = new CancellationTokenSource(TimeSpan.FromMinutes(3));
        zip.Add(ArchiveWriteEntry.File("zeros.bin", () => new ZeroSource(1L << 32)), limit.Token);
    }
}

internal sealed class NonSeekableInput(byte[] content) : Stream {
    private readonly MemoryStream _inner = new(content, writable: false);
    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => _inner.Read(buffer, offset, Math.Min(count, 4093));
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}

internal sealed class NonSeekableOutput(Stream target) : Stream {
    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override void Flush() => target.Flush();
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => target.Write(buffer, offset, count);
    protected override void Dispose(bool disposing) {
        if (disposing) target.Dispose();
        base.Dispose(disposing);
    }
}

internal sealed class ZeroSource(long length) : Stream {
    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => length;
    public override long Position { get; set; }
    public override int Read(byte[] buffer, int offset, int count) {
        int actual = (int)Math.Min(count, Math.Max(0, length - Position));
        Array.Clear(buffer, offset, actual);
        Position += actual;
        return actual;
    }
    public override long Seek(long offset, SeekOrigin origin) => Position = origin switch {
        SeekOrigin.Begin => offset,
        SeekOrigin.Current => checked(Position + offset),
        SeekOrigin.End => checked(length + offset),
        _ => throw new ArgumentOutOfRangeException(nameof(origin))
    };
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
