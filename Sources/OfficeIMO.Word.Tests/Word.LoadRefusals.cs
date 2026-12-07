using System.IO.Compression;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void Load_RefusesAPartWithADoctypeAndNamesIt() {
        var package = new MemoryStream();
        using (WordDocument template = WordDocument.Create()) {
            template.AddParagraph("placeholder");
            template.Save(package);
        }
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            string xml = ReadReviewMarkupEntry(archive, "word/document.xml");
            int root = xml.IndexOf("<w:document", StringComparison.Ordinal);
            ReplaceReviewMarkupEntry(archive, "word/document.xml",
                xml.Substring(0, root) + "<!DOCTYPE w:document [<!ENTITY e \"x\">]>" + xml.Substring(root));
        }
        package.Position = 0;

        Exception exception = Assert.ThrowsAny<Exception>(() => WordDocument.Load(package).Dispose());
        string messages = string.Join(" | ", Enumerable.Repeat(exception, 1)
            .Concat(EnumerateInnerExceptions(exception)).Select(item => item.Message));
        Assert.Contains("DOCTYPE", messages, StringComparison.Ordinal);
    }

    private static IEnumerable<Exception> EnumerateInnerExceptions(Exception exception) {
        for (Exception? inner = exception.InnerException; inner != null; inner = inner.InnerException) yield return inner;
    }
}
