using System.Runtime.InteropServices;
using OfficeIMO.Internal;
using Xunit;

namespace OfficeIMO.Shared.Tests;

public sealed class OfficeFileReadTests : IDisposable {
    private readonly string _root = Path.Combine(Path.GetTempPath(), "officeimo-read-" + Guid.NewGuid().ToString("N"));
    private readonly string _path;

    public OfficeFileReadTests() {
        Directory.CreateDirectory(_root);
        _path = Path.Combine(_root, "state.bin");
    }

    public void Dispose() => Directory.Delete(_root, recursive: true);

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AFileIsReadUpToTheLimit(bool asynchronous) {
        byte[] content = Enumerable.Range(0, 100_000).Select(value => (byte)value).ToArray();
        File.WriteAllBytes(_path, content);
        Task<byte[]> Read(long limit) => asynchronous ? OfficeFile.ReadAllBytesAsync(_path, limit) : Task.Run(() => OfficeFile.ReadAllBytes(_path, limit));

        Assert.Equal(content, await Read(content.Length));
        OfficeLimitExceededException error = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => Read(content.Length - 1));
        Assert.Equal(content.Length - 1, error.Limit);
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => Read(0));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task AStreamWithoutALengthStopsAtTheLimit(bool asynchronous) {
        Task<byte[]> Read(Stream stream, long limit) => asynchronous
            ? OfficeFile.ReadAllBytesAsync(stream, limit) : Task.Run(() => OfficeFile.ReadAllBytes(stream, limit));
        using var exact = new ForwardStream(5000);
        Assert.Equal(5000, (await Read(exact, 5000)).Length);
        using var endless = new ForwardStream(long.MaxValue);

        await Assert.ThrowsAsync<OfficeLimitExceededException>(() => Read(endless, 200_000));

        Assert.Equal(200_001, endless.Delivered);
        Assert.True(endless.CanRead);
    }

    [Fact]
    public void AStreamIsReadFromItsCurrentPosition() {
        using var stream = new MemoryStream(new byte[] { 1, 2, 3, 4 }) { Position = 2 };

        Assert.Equal(new byte[] { 3, 4 }, OfficeFile.ReadAllBytes(stream, 2));
    }

    [Theory]
    [InlineData("docs", true)]
    [InlineData("docs/missing/image.png", true)]
    [InlineData("docs/../other/image.png", false)]
    [InlineData("docs-old/image.png", false)]
    public void AFolderContainsOnlyItsOwnPaths(string path, bool expected) {
        string docs = Path.Combine(_root, "docs");
        Directory.CreateDirectory(docs);

        Assert.Equal(expected, OfficeFile.IsSameOrInside(Path.Combine(_root, path), docs));
        Assert.Equal(expected, OfficeFile.IsSameOrInside(Path.Combine(_root, path), docs + Path.DirectorySeparatorChar));
    }

    [Fact]
    public void AFolderThatDiffersOnlyInLetterCaseIsOutsideOnLinux() {
        // An empty folder on tmpfs gives no hint about letter case.
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Linux) || !Directory.Exists("/dev/shm")) return;
        string root = Path.Combine("/dev/shm", "officeimo-read-" + Guid.NewGuid().ToString("N"));
        string docs = Directory.CreateDirectory(Path.Combine(root, "docs")).FullName;
        try {
            string other = Directory.CreateDirectory(Path.Combine(root, "DOCS")).FullName;
            Assert.False(OfficeFile.IsSameOrInside(Path.Combine(other, "image.png"), docs));
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }

#if NET
    [Fact]
    public void LinksAreFollowedWithoutFileIdentities() {
        string docs = Directory.CreateDirectory(Path.Combine(_root, "docs")).FullName;
        string outside = Directory.CreateDirectory(Path.Combine(_root, "outside")).FullName;
        string inside = Directory.CreateDirectory(Path.Combine(docs, "images")).FullName;
        string leaving = Path.Combine(docs, "leaving"), staying = Path.Combine(docs, "staying"), alias = Path.Combine(_root, "alias");
        LinkFolder(leaving, outside);
        LinkFolder(staying, inside);
        LinkFolder(alias, docs);
        try {
            Assert.False(OfficePathIdentity.IsContainedInByRuntimeLinks(Path.Combine(leaving, "logo.png"), docs));
            Assert.True(OfficePathIdentity.IsContainedInByRuntimeLinks(Path.Combine(staying, "logo.png"), docs));
            Assert.True(OfficePathIdentity.IsContainedInByRuntimeLinks(Path.Combine(docs, "logo.png"), alias));
            Assert.False(OfficePathIdentity.IsContainedInByRuntimeLinks(docs + "-old", docs));
        } finally {
            foreach (string link in new[] { leaving, staying, alias }) Directory.Delete(link);
        }
    }

    [Fact]
    public void AParentStepInALinkTargetLeavesTheFolderTheLinkBeforeItLedTo() {
        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return; // Windows shortens such a target before it follows it.
        string docs = Directory.CreateDirectory(Path.Combine(_root, "docs")).FullName;
        string deep = Directory.CreateDirectory(Path.Combine(_root, "outside", "deep")).FullName;
        File.WriteAllText(Path.Combine(docs, "logo.png"), "inside");
        File.WriteAllText(Path.Combine(_root, "outside", "logo.png"), "outside");
        Directory.CreateSymbolicLink(Path.Combine(docs, "hop"), deep);
        string link = Path.Combine(docs, "linked.png");
        File.CreateSymbolicLink(link, "hop/../logo.png");
        Assert.Equal("outside", File.ReadAllText(link));

        Assert.False(OfficeFile.IsSameOrInside(link, docs));
        Assert.False(OfficePathIdentity.IsContainedInByRuntimeLinks(link, docs));
    }

    private static void LinkFolder(string link, string target) {
        try {
            Directory.CreateSymbolicLink(link, target);
        } catch (Exception exception) when (exception is IOException or UnauthorizedAccessException) {
            // Windows allows links only in developer mode or as an administrator. A junction needs neither.
            using var process = System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo("cmd.exe", $"/c mklink /J \"{link}\" \"{target}\"") { CreateNoWindow = true, RedirectStandardOutput = true })!;
            process.WaitForExit();
            Assert.Equal(0, process.ExitCode);
        }
    }
#endif

    private sealed class ForwardStream(long length) : Stream {
        private bool _open = true;
        internal long Delivered { get; private set; }
        public override bool CanRead => _open;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override int Read(byte[] buffer, int offset, int count) {
            int read = (int)Math.Min(count, length - Delivered);
            Delivered += read;
            return read;
        }
        protected override void Dispose(bool disposing) { _open = false; base.Dispose(disposing); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
