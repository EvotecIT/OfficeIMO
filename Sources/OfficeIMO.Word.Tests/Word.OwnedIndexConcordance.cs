using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void IndexConcordanceSkipsExtensionsAndInactiveCompatibilityContent() {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        const string instruction = " XE \"Visible entry\" ";

        using var source = new MemoryStream();
        using (WordDocument seed = WordDocument.Create()) {
            seed.AddParagraph("Visible phrase.");
            seed.Save(source);
        }

        using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            const string partName = "word/document.xml";
            ZipArchiveEntry part = archive.GetEntry(partName)!;
            XDocument markup;
            using (Stream input = part.Open()) markup = XDocument.Load(input, LoadOptions.PreserveWhitespace);
            XElement paragraph = markup.Root!.Element(w + "body")!.Element(w + "p")!;
            paragraph.Add(
                new XComment("keep this comment"),
                new XElement(mc + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "mc", mc.NamespaceName),
                    new XElement(mc + "Choice",
                        new XAttribute(XNamespace.Xmlns + "future", "urn:officeimo:test:future"),
                        new XAttribute("Requires", "future"),
                        new XElement(w + "r", new XElement(w + "t", "Inactive branch")),
                        new XElement(w + "fldSimple", new XAttribute(w + "instr", instruction))),
                    new XElement(mc + "Fallback", new XElement(w + "r", new XElement(w + "t", "Fallback text")))),
                new XElement(w + "extLst",
                    new XElement(w + "r", new XElement(w + "t", "Extension text")),
                    new XElement(w + "fldSimple", new XAttribute(w + "instr", instruction))));
            part.Delete();
            using Stream output = archive.CreateEntry(partName).Open();
            markup.Save(output, SaveOptions.DisableFormatting);
        }

        source.Position = 0;
        using WordDocument document = WordDocument.Load(source);
        WordIndexConcordanceReport report = document.MarkIndexEntries(new[] {
            new WordIndexConcordanceEntry("Visible phrase", "Visible entry"),
            new WordIndexConcordanceEntry("Inactive branch", "Inactive entry"),
            new WordIndexConcordanceEntry("Extension text", "Extension entry")
        });

        Assert.Equal(1, report.MarkedEntryCount);
        Assert.Equal(1, report.MatchedParagraphCount);

        using var saved = new MemoryStream();
        document.Save(saved);
        saved.Position = 0;
        using var outputArchive = new ZipArchive(saved, ZipArchiveMode.Read);
        using Stream outputPart = outputArchive.GetEntry("word/document.xml")!.Open();
        XElement savedParagraph = XDocument.Load(outputPart).Root!.Element(w + "body")!.Element(w + "p")!;
        XElement field = Assert.Single(savedParagraph.Elements(w + "fldSimple"));
        Assert.Equal(instruction, (string?)field.Attribute(w + "instr"));
        XElement extension = Assert.Single(savedParagraph.Elements(w + "extLst"));
        Assert.Same(extension, savedParagraph.Elements().Last());
        Assert.Equal("Extension text", extension.Element(w + "r")!.Element(w + "t")!.Value);
        Assert.Equal(instruction, (string?)extension.Element(w + "fldSimple")!.Attribute(w + "instr"));
        XElement choice = savedParagraph.Element(mc + "AlternateContent")!.Element(mc + "Choice")!;
        Assert.Equal("Inactive branch", choice.Element(w + "r")!.Element(w + "t")!.Value);
        Assert.Contains(savedParagraph.Nodes().OfType<XComment>(), comment => comment.Value == "keep this comment");
    }
}
