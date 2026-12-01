using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordDocumentSettingsRoundTripTests {
    [Fact]
    public void LoadStyleOverridesPreserveOtherDefinitionsAndRetainedEdits() {
        const string stylesPart = "word/styles.xml";
        using MemoryStream fixture = CopyFixture("DocumentWithTables.docx");
        EditPart(fixture, stylesPart, root => {
            root.SetAttributeValue(XNamespace.Xmlns + "vendor", Custom);
            root.SetAttributeValue(Mc + "Ignorable", (string?)root.Attribute(Mc + "Ignorable") + " vendor");
            XElement normal = root.Elements(W + "style").First(style => (string?)style.Attribute(W + "styleId") == "Normal");
            normal.Add(new XElement(Custom + "styleSource", new XComment("publishing rules"),
                new XElement(Mc + "AlternateContent",
                    new XElement(Mc + "Choice", new XAttribute("Requires", "w14"), new XElement(Custom + "branch", "choice")),
                    new XElement(Mc + "Fallback", new XElement(Custom + "branch", "fallback")))));
            var footer = root.Elements(W + "style").FirstOrDefault(style => (string?)style.Attribute(W + "styleId") == "Footer");
            if (footer == null) {
                footer = new XElement(W + "style", new XAttribute(W + "type", "paragraph"), new XAttribute(W + "styleId", "Footer"));
                root.Add(footer);
            }
            footer.SetElementValue(W + "name", null);
            footer.AddFirst(new XElement(W + "name", new XAttribute(W + "val", "Publisher-only footer")));
        });

        using (WordDocument readOnly = WordDocument.Load(new MemoryStream(fixture.ToArray()),
                   new WordLoadOptions { OverrideStyles = true, AccessMode = DocumentAccessMode.ReadOnly })) {
            Assert.Equal("Publisher-only footer", readOnly.Styles["Footer"].Name);
        }

        using WordDocument document = WordDocument.Load(fixture, new WordLoadOptions { OverrideStyles = true });
        WordStyle held = document.Styles["TableGrid"];
        WordParagraph paragraph = document.AddParagraph("pending after applying style overrides");
        document.AddSection();
        held.Name = "Retained table grid";
        paragraph.Text = "edited after applying style overrides";
        byte[] bytes = document.ToBytes();
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.NotEqual("Publisher-only footer", reopened.Styles["Footer"].Name);
        Assert.Equal("Retained table grid", reopened.Styles["TableGrid"].Name);
        Assert.Contains(reopened.Paragraphs, candidate => candidate.Text == "edited after applying style overrides");

        using var package = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = package.GetEntry(stylesPart)!.Open();
        XElement metadata = XDocument.Load(xml).Descendants(Custom + "styleSource").Single();
        Assert.Single(metadata.Nodes().OfType<XComment>(), comment => comment.Value == "publishing rules");
        Assert.Equal(new[] { "choice", "fallback" }, metadata.Element(Mc + "AlternateContent")!.Elements().Select(branch => branch.Value));
    }
}
