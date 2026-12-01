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
ZipCompressionMethod method = args.Contains("--bzip2") ? ZipCompressionMethod.BZip2 : ZipCompressionMethod.Zstandard;
bool zip64 = args.Contains("--zip64");
byte[] content = Encoding.UTF8.GetBytes(string.Concat(Enumerable.Repeat("Zstandard ZIP sample.\n", 5000)));
File.WriteAllBytes(Path.Combine(root, "expected.bin"), content);

foreach (bool descriptors in new[] { false, true }) {
    string route = descriptors ? "direct" : "staged";
    using (var output = new NonSeekableOutput(File.Create(Path.Combine(root, route + ".zip"))))
    using (var zip = new ZipArchiveWriter(output, new() {
        Compression = method,
        UseDataDescriptors = descriptors
    }, leaveOpen: true)) {
        zip.AddDirectory("docs");
        zip.AddFile("docs/café.txt", content);
        zip.AddFile("deflate.bin", content, compression: ZipCompressionMethod.Deflate);
        zip.AddFile("store.bin", new byte[] { 1, 2, 3 }, compression: ZipCompressionMethod.Stored);
        zip.AddFile("known-empty.bin", Array.Empty<byte>());
        using (zip.CreateEntry("unknown-empty.bin")) { }
        using Stream entry = zip.CreateEntry("streamed.bin");
        for (int offset = 0; offset < content.Length; offset += 4093)
            entry.Write(content, offset, Math.Min(4093, content.Length - offset));
    }

    if (zip64) {
        using var output = new NonSeekableOutput(File.Create(Path.Combine(root, route + "-zip64.zip")));
        using var zip = new ZipArchiveWriter(output, new() {
            Compression = method,
            UseDataDescriptors = descriptors
        }, leaveOpen: true);
        using var content64 = new ZeroSource(1L << 32);
        using var limit = new CancellationTokenSource(TimeSpan.FromMinutes(3));
        zip.AddFile("zeros.bin", content64, cancellationToken: limit.Token);
    }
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
