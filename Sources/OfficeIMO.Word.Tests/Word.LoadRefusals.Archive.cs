using System.IO.Compression;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Load_RefusesAPackageWithADuplicateMemberAndSaysSo() {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.AddParagraph("placeholder");
            template.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write(xml);
        }
        package.Position = 0;

        Assert.Contains("duplicate", LoadRefusalMessages(package), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void Load_RefusesATruncatedPackageAndSaysSo() {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.AddParagraph("placeholder");
            template.Save(package);
        }
        var truncated = new MemoryStream(package.ToArray(), 0, (int)package.Length - 64);

        Assert.Contains("truncated", LoadRefusalMessages(truncated), StringComparison.OrdinalIgnoreCase);
    }

    private static string LoadRefusalMessages(Stream package) {
        Exception exception = Assert.ThrowsAny<Exception>(() => WordDocument.Load(package).Dispose());
        return string.Join(" | ", Enumerable.Repeat(exception, 1)
            .Concat(EnumerateInnerExceptions(exception)).Select(item => item.Message));
    }
}
