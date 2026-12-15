using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RoundTripClearingOnePictureColorKeepsItsPeer(bool clearSource) {
        using var original = WordDocument.Create();
        using var png = new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR4nGP4z8APRAwQCgAhVgQ5cqX/DQAAAABJRU5ErkJggg=="));
        WordImage image = original.AddParagraph().AddImage(png, null, null, new OfficeIMO.Word.WordImageOptions { FileName = "picture.png" });
        image.ColorChangeFrom = OfficeColor.Red;
        image.ColorChangeTo = OfficeColor.Lime;
        using var edited = WordDocument.Load(new MemoryStream(original.ToBytes()));
        WordImage loaded = Assert.Single(edited.Images);

        if (clearSource) loaded.ColorChangeFrom = null;
        else loaded.ColorChangeTo = null;

        using var reopened = WordDocument.Load(new MemoryStream(edited.ToBytes()));
        WordImage saved = Assert.Single(reopened.Images);
        Assert.Equal(clearSource ? OfficeColor.Lime : OfficeColor.Red,
            clearSource ? saved.ColorChangeTo : saved.ColorChangeFrom);

        if (clearSource) loaded.ColorChangeTo = null;
        else loaded.ColorChangeFrom = null;
        using var cleared = WordDocument.Load(new MemoryStream(edited.ToBytes()));
        WordImage clearedImage = Assert.Single(cleared.Images);
        Assert.Null(clearedImage.ColorChangeFrom);
        Assert.Null(clearedImage.ColorChangeTo);
    }

    [Fact]
    public void RoundTripRemovingListRemovesAnItemContainingOnlyAnInlineControl() {
        using var original = WordDocument.Create();
        original.AddParagraph("Retained paragraph");
        WordList list = original.AddList(WordListStyle.Numbered);
        WordParagraph item = list.AddItem("Placeholder");
        Assert.Equal("Placeholder", item.Text);
        WordPartXml.EditBody(original, body => {
            Paragraph paragraph = body.Descendants<Paragraph>().Single(candidate => candidate.InnerText == "Placeholder");
            paragraph.RemoveAllChildren<Run>();
            paragraph.Append(new SdtRun(new SdtProperties(new Tag { Val = "only-control" }),
                new SdtContentRun(new Run(new Text("Remove this item")))));
        });
        using var edited = WordDocument.Load(new MemoryStream(original.ToBytes()));

        Assert.Single(edited.Lists).Remove();

        using var reopened = WordDocument.Load(new MemoryStream(edited.ToBytes()));
        Assert.Empty(reopened.Lists);
        Assert.Equal("Retained paragraph", Assert.Single(reopened.Paragraphs).Text);
    }

    [Fact]
    public void RoundTripDetachedLevelCannotEditReplacementAfterOpeningSdkPackage() {
        using var edited = WordDocument.Create();
        WordList list = edited.AddList(WordListStyle.Numbered);
        list.AddItem("Numbered item");
        WordListNumbering numbering = list.Numbering;
        WordListLevel removed = numbering.Levels[0];
        numbering.RemoveAllLevels();
        WordListLevel replacement = numbering.AddLevel(new WordListLevel(WordListLevelKind.Decimal));
        Assert.Equal(removed.LevelIndex, replacement.LevelIndex);
        replacement.StartNumberingValue = 6;

        Exception? staleEdit = Record.Exception(() => { removed.StartNumberingValue = 19; });
        if (staleEdit != null) Assert.IsType<InvalidOperationException>(staleEdit);

        using var reopened = WordDocument.Load(new MemoryStream(edited.ToBytes()));
        Assert.Equal(6, Assert.Single(Assert.Single(reopened.Lists).Numbering.Levels).StartNumberingValue);
    }

    [Fact]
    public void RoundTripClonedListKeepsCommentsAndProcessingInstructions() {
        using var original = WordDocument.Create();
        WordList list = original.AddList(WordListStyle.Numbered);
        WordParagraph item = list.AddItem("Numbered item");
        WordPartXml.EditNumbering(original, numbering =>
            Assert.Single(numbering.Elements<NumberingInstance>(), n => n.NumberID!.Value == list.NumberId)
                .AppendChild(new LevelOverride(new StartOverrideNumberingValue { Val = 3 }) { LevelIndex = 0 }));
        // The override is annotated in a second edit: an edit writes back the comments of elements the part already has.
        WordPartXml.EditNumbering(original, numbering => {
            var instance = Assert.Single(numbering.Elements<NumberingInstance>(), n => n.NumberID!.Value == list.NumberId);
            var definition = Assert.Single(numbering.Elements<AbstractNum>(),
                n => n.AbstractNumberId!.Value == instance.AbstractNumId!.Val!.Value);
            Annotate(definition, "definition");
            Annotate(instance, "instance");
            Annotate(instance.GetFirstChild<LevelOverride>()!, "override");
        });
        WordPartXml.EditBody(original, body => Annotate(Assert.Single(body.Elements<Paragraph>(), paragraph =>
            paragraph.InnerText == item.Text), "item"));
        using var edited = WordDocument.Load(new MemoryStream(original.ToBytes()));

        int cloneId = Assert.Single(edited.Lists).Clone().NumberId;

        using var saved = new ZipArchive(new MemoryStream(edited.ToBytes()), ZipArchiveMode.Read);
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XDocument numberPart = InlineEditingXml(saved, "word/numbering.xml");
        XDocument document = InlineEditingXml(saved, "word/document.xml");
        XElement clone = Assert.Single(numberPart.Root!.Elements(w + "num"), n => (int?)n.Attribute(w + "numId") == cloneId);
        int? abstractId = (int?)clone.Element(w + "abstractNumId")!.Attribute(w + "val");
        XElement cloneDefinition = Assert.Single(numberPart.Root.Elements(w + "abstractNum"),
            n => (int?)n.Attribute(w + "abstractNumId") == abstractId);
        XElement clonedItem = Assert.Single(document.Descendants(w + "p"), p =>
            (int?)p.Element(w + "pPr")?.Element(w + "numPr")?.Element(w + "numId")?.Attribute(w + "val") == cloneId);
        AssertAnnotations(cloneDefinition, "definition");
        AssertAnnotations(clone, "instance");
        AssertAnnotations(Assert.Single(clone.Elements(w + "lvlOverride")), "override");
        AssertAnnotations(clonedItem, "item");
    }

    private static void Annotate(OpenXmlElement element, string name) {
        element.Append(new OpenXmlMiscNode(XmlNodeType.Comment, $"<!--{name}-->"));
        element.Append(new OpenXmlMiscNode(XmlNodeType.ProcessingInstruction, $"<?review {name}?>"));
    }

    private static void AssertAnnotations(XElement element, string name) {
        Assert.Contains(element.Nodes().OfType<XComment>(), comment => comment.Value == name);
        Assert.Contains(element.Nodes().OfType<XProcessingInstruction>(), instruction =>
            instruction.Target == "review" && instruction.Data == name);
    }
}
