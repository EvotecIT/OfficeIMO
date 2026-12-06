using System.IO.Compression;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OpenXmlPackageSaveCancellationTests {
    [Fact]
    public void SaveUnderACancellableTokenWritesTheSamePackageContent() {
        using OfficeOpcEditablePackage package = CreateWithLargeParts();
        byte[] expected = Save(package, CancellationToken.None);
        using var cancellation = new CancellationTokenSource();

        byte[] actual = Save(package, cancellation.Token);

        var expectedEntries = ReadEntries(expected);
        var actualEntries = ReadEntries(actual);
        Assert.Equal(expectedEntries.Select(entry => entry.Name), actualEntries.Select(entry => entry.Name));
        for (int i = 0; i < expectedEntries.Count; i++) Assert.Equal(expectedEntries[i].Content, actualEntries[i].Content);
        using OfficeOpcEditablePackage reopened = OfficeOpcEditablePackage.Open(new MemoryStream(actual));
        using var first = reopened.ReadPart("/media/first.bin");
        Assert.Equal(LargeContent(1), first.Array.AsSpan(0, first.Length).ToArray());
    }

    [Fact]
    public void SaveUnderACancelledTokenStopsBeforeWriting() {
        using OfficeOpcEditablePackage package = CreateWithLargeParts();
        using var output = new MemoryStream();

        Assert.ThrowsAny<OperationCanceledException>(() =>
            package.Save(output, null, prepareLargeParts: true, new CancellationToken(canceled: true)));
        Assert.Equal(0, output.Length);
    }

    private static OfficeOpcEditablePackage CreateWithLargeParts() {
        var package = OfficeOpcEditablePackage.Create(new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        // Two parts above the parallel preparation threshold, so the default save prepares them side by side.
        package.CreateBinaryPart("/media/first.bin", "application/octet-stream", LargeContent(1));
        package.CreateBinaryPart("/media/second.bin", "application/octet-stream", LargeContent(2));
        return package;
    }

    private static byte[] LargeContent(int seed) {
        var bytes = new byte[300 * 1024];
        new Random(seed).NextBytes(bytes);
        return bytes;
    }

    private static byte[] Save(OfficeOpcEditablePackage package, CancellationToken token) {
        using var output = new MemoryStream();
        package.Save(output, null, prepareLargeParts: true, token);
        return output.ToArray();
    }

    private static List<(string Name, byte[] Content)> ReadEntries(byte[] package) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        return archive.Entries.Select(entry => {
            using var content = new MemoryStream();
            using (Stream stream = entry.Open()) stream.CopyTo(content);
            return (entry.FullName, content.ToArray());
        }).ToList();
    }
}
