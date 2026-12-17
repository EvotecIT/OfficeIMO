using Xunit;

namespace OfficeIMO.Xps.Tests;

public sealed class NativeSaveLifecycleTests {
    [Fact]
    public async Task SaveBindsOnlySuccessfulPathsAndLeavesStreamsOpen() {
        var document = XpsDocument.Create();
        Assert.Throws<InvalidOperationException>(() => document.Save());
        string directory = Path.Combine(Path.GetTempPath(), "OfficeIMO-Xps-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try {
            string first = Path.Combine(directory, "first.xps");
            document.Save(first);
            Assert.Equal(Path.GetFullPath(first), document.FilePath);
            string blocked = Path.Combine(directory, "blocked");
            File.WriteAllText(blocked, "occupied");
            Assert.ThrowsAny<IOException>(() => document.Save(Path.Combine(blocked, "file.xps")));
            Assert.Equal(Path.GetFullPath(first), document.FilePath);
            using var output = new MemoryStream();
            document.Save(output);
            Assert.True(output.CanWrite);
            Assert.Equal(Path.GetFullPath(first), document.FilePath);
            Assert.Equal(document.ToBytes(), output.ToArray());
            var reopened = XpsDocument.Load(first);
            Assert.Equal(Path.GetFullPath(first), reopened.FilePath);
            reopened.Save();
            Assert.NotEmpty(File.ReadAllBytes(first));
            int reports = 0;
            using var loaded = await XpsDocument.LoadAsync(first, new XpsLoadOptions { OnReport = _ => reports++ });
            Assert.Equal(Path.GetFullPath(first), loaded.FilePath);
            Assert.Equal(1, reports);
            await loaded.SaveAsync();
        } finally { Directory.Delete(directory, recursive: true); }
    }

    [Fact]
    public async Task AsyncLoadBoundsOnlyTheRemainingPackageAndLeavesItsStreamOpen() {
        using var source = XpsDocument.Create();
        source.AddPage();
        byte[] bytes = source.ToBytes();
        using var stream = new MemoryStream(new byte[] { 1, 2 }.Concat(bytes).ToArray());
        var options = new XpsLoadOptions { MaxInputBytes = bytes.Length };
        var limit = await Assert.ThrowsAsync<OfficeLimitExceededException>(() => XpsDocument.LoadAsync(stream, options));
        Assert.Equal(nameof(XpsLoadOptions.MaxInputBytes), limit.LimitName);

        stream.Position = 2;
        using (var loaded = await XpsDocument.LoadAsync(stream, options)) {
            Assert.Single(loaded.Pages);
            Assert.Null(loaded.FilePath);
        }
        Assert.Equal(stream.Length, stream.Position);
        stream.Position = 2;
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => XpsDocument.LoadAsync(stream, options, new CancellationToken(true)));
        Assert.Equal(2L, stream.Position);
    }
}
