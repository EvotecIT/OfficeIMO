using System.IO;
using System.Linq;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public class WordParagraphIdentityTests {
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XName ParaId = XName.Get("paraId", "http://schemas.microsoft.com/office/word/2010/wordml");

    [Fact]
    public void NewParagraphs_GetTheirOwnIdsAndExistingOnesKeepTheirs() {
        byte[] source = WordSavedDocument();
        string[] before = Ids(source);
        Assert.NotEmpty(before);

        string[] first = Ids(AddParagraphs(source, "Added", "Added"));
        Assert.Equal(before, first.Where(before.Contains));
        Assert.Equal(before.Length + 2, first.Length);
        Assert.Equal(first.Length, first.Distinct().Count());
        Assert.All(first, id => Assert.InRange(uint.Parse(id, System.Globalization.NumberStyles.HexNumber), 1u, 0x7FFFFFFFu));
        Assert.Equal(first, Ids(AddParagraphs(source, "Added", "Added")));
        // Two people who each add a paragraph to their copy must not choose the same id.
        Assert.NotEqual(Ids(AddParagraphs(source, "Mine")).Except(before), Ids(AddParagraphs(source, "Theirs")).Except(before));
    }

    [Fact]
    public void DocumentWithoutParagraphIds_StaysWithoutThem() {
        using var stream = new MemoryStream();
        using (var document = WordDocument.Create()) {
            document.AddParagraph("One");
            document.Save(stream);
        }
        Assert.Empty(Ids(AddParagraphs(stream.ToArray(), "Two")));
    }

    private static byte[] WordSavedDocument() =>
        File.ReadAllBytes(Path.Combine(System.AppContext.BaseDirectory, "Documents", "DocumentWithSection.docx"));

    private static byte[] AddParagraphs(byte[] source, params string[] texts) {
        using var document = WordDocument.Load(new MemoryStream(source));
        foreach (string text in texts) document.AddParagraph(text);
        using var output = new MemoryStream();
        document.Save(output);
        return output.ToArray();
    }

    private static string[] Ids(byte[] package) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(package));
        using Stream part = archive.GetEntry("word/document.xml")!.Open();
        return XDocument.Load(part).Descendants(W + "p").Select(paragraph => (string?)paragraph.Attribute(ParaId)).Where(id => id != null).Select(id => id!).ToArray();
    }
}
