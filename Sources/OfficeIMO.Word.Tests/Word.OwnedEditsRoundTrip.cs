using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using SVG = DocumentFormat.OpenXml.Office2019.Drawing.SVG;
using OfficeIMO.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void OwnedEdits_ReplacingTextBoxTableCellParagraphReturnsAttachedParagraph() {
        using var document = WordDocument.Load(new MemoryStream(TextBoxTableFixture()));
        WordTableCell cell = Assert.Single(Assert.Single(TextBoxTable(document).Rows).Cells);
        WordParagraph replacement = cell.AddParagraph("Replacement", removeExistingParagraphs: true);
        replacement.Text = "Edited replacement";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordTableCell saved = Assert.Single(Assert.Single(TextBoxTable(reopened).Rows).Cells);
        Assert.Equal("Edited replacement", Assert.Single(saved.Paragraphs).Text);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OwnedEdits_NewTextBoxTableCellSurvivesSavingAndSectionSplitting(bool split) {
        using var document = WordDocument.Load(new MemoryStream(TextBoxTableFixture()));
        Assert.Single(TextBoxTable(document).Rows).AddCell();
        if (split) {
            using WordDocument piece = Assert.Single(document.SplitBySection());
            using var reopened = WordDocument.Load(new MemoryStream(piece.ToBytes()));
            Assert.Equal(2, Assert.Single(TextBoxTable(reopened).Rows).Cells.Count);
        } else {
            using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(2, Assert.Single(TextBoxTable(reopened).Rows).Cells.Count);
        }
    }

    [Fact]
    public void OwnedEdits_TextBoxTablePropertyChangeSurvivesSaving() {
        using var document = WordDocument.Load(new MemoryStream(TextBoxTableFixture()));
        Assert.Single(Assert.Single(TextBoxTable(document).Rows).Cells).ShadingFillValue = "ABCDEF";
        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal("ABCDEF", Assert.Single(Assert.Single(TextBoxTable(reopened).Rows).Cells).ShadingFillValue);
    }

    [Fact]
    public void OwnedEdits_RemoveImageParagraphInTrackedInsertionKeepsNeighboringRuns() {
        using var fixture = WordDocument.Create();
        WordParagraph host = fixture.AddParagraph();
        host.AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"), OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        host.Edit(paragraph => {
            Run picture = Assert.Single(paragraph.Elements<Run>(), run => run.Descendants<A.Blip>().Any());
            picture.Remove();
            paragraph.Append(new Run(new Text("Before")), new InsertedRun(picture) { Id = "1", Author = "Editor" }, new Run(new Text("After")));
        });

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Single(document.Images).Paragraph.Remove();

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Empty(reopened.Images);
        Assert.Equal(new[] { "Before", "After" }, reopened.Paragraphs.Select(p => p.Text).Where(text => text.Length != 0));
        Assert.Empty(WordPartXml.MainPart(reopened).Parts(WordPackageView.ImageRelationshipType));
    }

    [Fact]
    public void OwnedEdits_DetachedShapeKeepsItsDrawingIdReservedAfterValidation() {
        using var document = WordDocument.Create();
        var detached = new WordParagraph(document);
        detached.AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20));
        document.ValidateDocument();
        document.AddParagraph().AddShape(OfficePresetShapeType.Rectangle, OfficeLength.Points(20), OfficeLength.Points(20));
        document.AddParagraph(detached);

        using var zip = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        uint[] ids = InlineEditingXml(zip, "word/document.xml").Descendants(wp + "docPr").Select(node => (uint)node.Attribute("id")!).ToArray();
        Assert.Equal(2, ids.Length);
        Assert.NotEqual(ids[0], ids[1]);
    }

    [Fact]
    public void OwnedEdits_RemoveStandaloneInlineControlRemovesItsHostParagraph() {
        using var fixture = WordDocument.Create();
        fixture.AddParagraph("Keep");
        fixture.AddParagraph().AddCheckBox(tag: "approval");
        int originalCount = WordPartXml.Body(fixture).Elements<Paragraph>().Count();

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Single(document.Paragraphs, p => p.CheckBox?.Tag == "approval").Remove();

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        var saved = reopened.MainDocumentPart!.Document.Body!.Elements<Paragraph>().ToArray();
        Assert.Equal(originalCount - 1, saved.Length);
        Assert.Contains(saved, p => p.InnerText == "Keep");
    }

    [Fact]
    public void OwnedEdits_RemovingListPrunesItsHyperlinkAndKeepsTheOutsideLink() {
        using var fixture = WordDocument.Create();
        WordList list = fixture.AddList(WordListStyle.Numbered);
        list.AddItem(string.Empty).AddHyperlink("Remove", new Uri("https://example.test/list"));
        fixture.AddParagraph().AddHyperlink("Keep", new Uri("https://example.test/keep"));

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Single(document.Lists).Remove();

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        MainDocumentPart main = reopened.MainDocumentPart!;
        Assert.Equal("https://example.test/keep", Assert.Single(main.HyperlinkRelationships).Uri.AbsoluteUri);
        Assert.Equal("Keep", Assert.Single(main.Document.Descendants<Hyperlink>()).InnerText);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OwnedEdits_ImageUsesAndRemovesSvgInCompatibilityChoice(bool remove) {
        const string svgNamespace = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
        const string markup = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"24\" height=\"24\"><rect width=\"24\" height=\"24\" fill=\"red\"/></svg>";
        byte[] expected = System.Text.Encoding.UTF8.GetBytes(markup);
        using var fixture = WordDocument.Create();
        fixture.AddParagraph().AddImage(new MemoryStream(expected), OfficeLength.Pixels(24), OfficeLength.Pixels(24), new OfficeIMO.Word.WordImageOptions { FileName = "square.svg" });
        WordPartXml.EditDocument(fixture, root => {
            SVG.SVGBlip svg = Assert.Single(root.Descendants<SVG.SVGBlip>());
            OpenXmlCompositeElement extension = (OpenXmlCompositeElement)svg.Parent!;
            svg.Remove();
            var choice = new AlternateContentChoice(svg) { Requires = "asvg" };
            choice.AddNamespaceDeclaration("asvg", svgNamespace);
            extension.Append(new AlternateContent(choice, new AlternateContentFallback()));
        });

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        if (!remove) {
            Assert.Equal(expected, Assert.Single(document.Images).ToBytes());
        } else {
            Assert.Single(document.Images).Remove();
            using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            Assert.Empty(reopened.MainDocumentPart!.ImageParts);
        }
    }

    [Fact]
    public void OwnedEdits_HeaderWatermarkRemainsReadableAfterDisposal() {
        using var fixture = WordDocument.Create();
        WordSection section = fixture.Sections[0];
        _ = new WordWatermark(fixture, section, section.PageSetup.Header, new WordWatermarkOptions { Text = "Draft" });
        WordWatermark watermark;
        using (var reopened = WordDocument.Load(new MemoryStream(fixture.ToBytes()))) {
            watermark = Assert.Single(reopened.Sections[0].PageSetup.Header.Watermarks);
            Assert.Equal("Draft", watermark.Text);
        }
        Assert.Equal("Draft", watermark.Text);
    }

    [Fact]
    public void OwnedEdits_DisposedListLevelDoesNotRebindToReplacementAtTheSameIndex() {
        using var fixture = WordDocument.Create();
        fixture.AddList(WordListStyle.Numbered).AddItem("Item");
        WordListLevel retained;
        WordListLevel replacement;
        byte[] bytes;
        using (var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()))) {
            WordListNumbering numbering = Assert.Single(document.Lists).Numbering;
            retained = numbering.Levels[0];
            numbering.RemoveAllLevels();
            replacement = numbering.AddLevel(new WordListLevel(WordListLevelKind.Decimal));
            replacement.StartNumberingValue = 19;
            bytes = document.ToBytes();
        }

        Assert.Equal(19, replacement.StartNumberingValue);
        Assert.NotEqual(19, ReadOldStart());
        using var reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(19, Assert.Single(Assert.Single(reopened.Lists).Numbering.Levels).StartNumberingValue);

        int? ReadOldStart() {
            try { return retained.StartNumberingValue; }
            catch (InvalidOperationException) { return null; }
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OwnedEdits_CloningImagePreservesXmlCommentsAndProcessingInstructions(bool otherDocument) {
        using var fixture = WordDocument.Create();
        fixture.AddParagraph("Source").AddImage(Path.Combine(_directoryWithImages, "EvotecLogo.png"),
            OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        WordNodeXml.Edit<DocumentFormat.OpenXml.Wordprocessing.Drawing>(fixture, Assert.Single(fixture.Images).ImageDrawingNode, drawing => {
            var blip = Assert.Single(drawing.Descendants<A.Blip>());
            blip.Append(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--picture comment-->"));
            blip.Append(new OpenXmlMiscNode(XmlNodeType.ProcessingInstruction, "<?picture keep?>"));
        });

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        using var other = otherDocument ? WordDocument.Create() : null;
        WordDocument destination = other ?? document;
        Assert.Single(document.Images).Clone(destination.AddParagraph("Copy"));

        using var zip = new ZipArchive(new MemoryStream(destination.ToBytes()), ZipArchiveMode.Read);
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var blips = InlineEditingXml(zip, "word/document.xml").Descendants(a + "blip").ToArray();
        Assert.Equal(otherDocument ? 1 : 2, blips.Length);
        Assert.All(blips, node => {
            Assert.Equal("picture comment", Assert.Single(node.Nodes().OfType<XComment>()).Value);
            Assert.Equal("keep", Assert.Single(node.Nodes().OfType<XProcessingInstruction>(), pi => pi.Target == "picture").Data);
        });
    }

    private static byte[] TextBoxTableFixture() {
        using var source = WordDocument.Create();
        WordTextBox box = source.AddTextBox("Box text");
        WordNodeXml.Edit<TextBoxContent>(source, box.BoxContentNode, content => content.Append(new Table(new TableProperties(),
            new TableGrid(new GridColumn { Width = "1600" }),
            new TableRow(new TableCell(new Paragraph(new Run(new Text("Original"))))))));
        return source.ToBytes();
    }

    private static WordTable TextBoxTable(WordDocument document) =>
        Assert.Single(Assert.Single(document.TextBoxes).Elements.OfType<WordTable>());
}
