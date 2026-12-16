using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.OpenXml;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void InlineEditingRoundTrip_RetainedCommentCannotEditAReplacementWithTheSameId() {
        using var document = WordDocument.Create();
        document.AddParagraph("First target").AddComment("First comment", "First author", "FA");
        WordComment removed = Assert.Single(document.Comments);
        WordComment stale = Assert.Single(document.Comments);
        removed.Remove();
        document.AddParagraph("Second target").AddComment("Second comment", "Second author", "SA");
        WordComment replacement = Assert.Single(document.Comments);
        Assert.Equal(removed.Id, replacement.Id);

        Assert.Throws<InvalidOperationException>(() => stale.Author = "Wrong author");
        replacement.Author = "Edited author";
        replacement.MarkResolved();

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordComment saved = Assert.Single(reopened.Comments);
        Assert.Equal("Edited author", saved.Author);
        Assert.Equal("Second comment", saved.Text);
        Assert.True(saved.IsResolved);
    }

    [Fact]
    public void InlineEditingRoundTrip_ParagraphProjectionIncludesAFieldResultAcrossParagraphs() {
        using var fixture = WordDocument.Create();
        WordPartXml.EditBody(fixture, body => {
            var first = new Paragraph(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" TOC ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("First entry")));
            body.PrependChild(first);
            first.InsertAfterSelf(new Paragraph(new Run(new Text("Second entry")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
        });

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Equal(new[] { "First entry", "Second entry" }, document.Paragraphs
            .Select(paragraph => paragraph.Text).Where(text => text.Length != 0));
        document.Paragraphs.First(paragraph => paragraph.Text == "First entry").Text = "Edited entry";
        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Edited entry", "Second entry" }, reopened.Paragraphs
            .Select(paragraph => paragraph.Text).Where(text => text.Length != 0));
    }

    [Fact]
    public void InlineEditingRoundTrip_ProjectedFieldRunsKeepLinkOrderAndStayOnTheVisibleSideOfMarkers() {
        using var fixture = WordDocument.Create();
        WordPartXml.EditBody(fixture, body => {
            var first = new Paragraph(
                new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" TOC ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                new Run(new Text("Before link")),
                new Hyperlink(new Run(new Text("Linked entry"))) { Anchor = "entry" },
                new Run(new Text("Before nested field"), new FieldChar { FieldCharType = FieldCharValues.Begin }),
                new Run(new FieldCode(" REF entry ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            body.PrependChild(first);
            first.InsertAfterSelf(new Paragraph(new Run(new Text("Last entry")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.End })));
        });
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        Assert.Equal(new[] { "Before link", "Linked entry", "Before nested field", "Last entry" }, ReadEntries(document));

        WordParagraph edited = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Before nested field");
        WordParagraph retained = Assert.Single(document.Paragraphs, paragraph => paragraph.Text == "Before nested field");
        edited.Text = "First edit";
        retained.Text = "Edited\tentry";
        Assert.Equal("Edited\tentry", retained.Text);

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { "Before link", "Linked entry", "Edited\tentry", "Last entry" }, ReadEntries(reopened));

        static string[] ReadEntries(WordDocument document) =>
            document.Paragraphs.Select(paragraph => paragraph.Text).Where(text => text.Length != 0).ToArray();
    }

    [Fact]
    public void InlineEditingRoundTrip_SplitKeepsOnlyThePieceWithTheMidBodyExtension() {
        using var fixture = WordDocument.Create();
        fixture.AddParagraph("First");
        fixture.AddParagraph("Second");
        fixture.AddSection();
        fixture.AddParagraph("Third");
        WordPartXml.EditBody(fixture, body => {
            var paragraphs = body.Elements<Paragraph>().Where(p => !string.IsNullOrEmpty(p.InnerText)).ToArray();
            paragraphs[0].InsertAfterSelf(Extension("mid-body"));
            body.Append(Extension("terminal"));
        });

        var pieces = fixture.SplitBySection();
        try {
            Assert.Equal(2, pieces.Count);
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace x = "urn:officeimo:split-review";
            using var firstZip = new ZipArchive(new MemoryStream(pieces[0].ToBytes()), ZipArchiveMode.Read);
            using var secondZip = new ZipArchive(new MemoryStream(pieces[1].ToBytes()), ZipArchiveMode.Read);
            var first = InlineEditingXml(firstZip, "word/document.xml").Root!.Element(w + "body")!.Elements().ToArray();
            var second = InlineEditingXml(secondZip, "word/document.xml").Root!.Element(w + "body")!.Elements().ToArray();
            XElement middle = Assert.Single(first, node => node.Name == x + "extLst" && (string?)node.Attribute("id") == "mid-body");
            Assert.Equal("First", middle.ElementsBeforeSelf(w + "p").Last().Value);
            Assert.Equal("Second", middle.ElementsAfterSelf(w + "p").First().Value);
            Assert.Equal(w + "sectPr", first[first.Length - 2].Name);
            Assert.Equal(w + "sectPr", second[second.Length - 2].Name);
            Assert.Equal("terminal", (string?)Assert.Single(second, node => node.Name == x + "extLst").Attribute("id"));
        } finally {
            foreach (WordDocument piece in pieces) piece.Dispose();
        }

        static OpenXmlUnknownElement Extension(string id) {
            var element = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:split-review");
            element.SetAttribute(new OpenXmlAttribute("id", string.Empty, id));
            return element;
        }
    }

    [Fact]
    public void InlineEditingRoundTrip_EquationTextChangesOnlyTheOuterFieldResult() {
        using var fixture = WordDocument.Create();
        WordPartXml.EditBody(fixture, body => body.PrependChild(new Paragraph(
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" EQ ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
            new Run(new FieldCode(" REF Number ")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }, new Text("2")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End }),
            new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }, new Text("42")),
            new Run(new FieldChar { FieldCharType = FieldCharValues.End }))));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        WordEquation equation = Assert.Single(document.Equations);
        Assert.Equal("42", equation.Text);
        equation.Text = "Updated result";

        byte[] bytes = document.ToBytes();
        using var saved = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Updated result", Assert.Single(saved.Equations).Text);
        using var reopened = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.Equal(new[] { "2", "Updated result" }, reopened.MainDocumentPart!.Document.Descendants<Text>().Select(node => node.Text));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void InlineEditingRoundTrip_DuotoneKeepsTheOtherColorAndItsTransform(bool schemeFirst) {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using var fixture = WordDocument.Create();
        fixture.AddParagraph().AddImage(imagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        var scheme = new A.SchemeColor(new A.Tint { Val = 50000 }) { Val = A.SchemeColorValues.Accent1 };
        var rgb = new A.RgbColorModelHex { Val = "304050" };
        var duotone = new A.Duotone();
        duotone.Append(schemeFirst ? new OpenXmlElement[] { scheme, rgb } : new OpenXmlElement[] { rgb, scheme });
        WordPartXml.EditDocument(fixture, root => Assert.Single(root.Descendants<A.Blip>()).PrependChild(duotone));

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordImage image = Assert.Single(document.Images);
        if (schemeFirst) image.DuotoneColor2 = OfficeColor.White;
        else image.DuotoneColor1 = OfficeColor.White;

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        var colors = Assert.Single(reopened.MainDocumentPart!.Document.Descendants<A.Duotone>()).ChildElements;
        Assert.Equal(2, colors.Count);
        var savedScheme = Assert.IsType<A.SchemeColor>(colors[schemeFirst ? 0 : 1]);
        Assert.Equal(A.SchemeColorValues.Accent1, savedScheme.Val!.Value);
        Assert.Equal(50000, savedScheme.GetFirstChild<A.Tint>()!.Val!.Value);
        Assert.Equal("FFFFFF", Assert.IsType<A.RgbColorModelHex>(colors[schemeFirst ? 1 : 0]).Val!.Value);
    }

    [Theory]
    [InlineData(WordTextWrapping.InLineWithText, WordTextWrapping.Square)]
    [InlineData(WordTextWrapping.Square, WordTextWrapping.InLineWithText)]
    public void InlineEditingRoundTrip_TextBoxParagraphStaysAttachedWhenWrappingChanges(
        WordTextWrapping before, WordTextWrapping after) {
        using var document = WordDocument.Create();
        WordTextBox box = document.AddTextBox("Original", new WordTextBoxOptions { Wrapping = before });
        WordParagraph retained = Assert.Single(box.Paragraphs);

        box.WrapText = after;
        retained.Text = "Edited";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordTextBox saved = Assert.Single(reopened.TextBoxes);
        Assert.Equal(after, saved.WrapText);
        Assert.Equal("Edited", Assert.Single(saved.Paragraphs).Text);
    }

    [Fact]
    public void InlineEditingRoundTrip_GetRunsIncludesTrackedInsertionsAndSkipsDeletions() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Original");
        paragraph.AddInsertedText("Inserted", "Reviewer");
        paragraph.AddDeletedText("Deleted", "Reviewer");
        WordParagraph inserted = Assert.Single(paragraph.GetRuns(), run => run.Text == "Inserted");
        inserted.Text = "Edited insertion";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var runs = reopened.Paragraphs.First().GetRuns();
        Assert.Equal(new[] { "Original", "Edited insertion" }, runs.Select(run => run.Text));
    }

    [Fact]
    public void InlineEditingRoundTrip_EditControlTextInTheActiveCompatibilityBranch() {
        using var fixture = WordDocument.Create();
        var paragraph = new Paragraph {
            InnerXml = """
                <w:sdt xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:sdtPr><w:tag w:val="subject"/></w:sdtPr>
                  <w:sdtContent>
                    <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                                         xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
                      <mc:Choice Requires="w14"><w:r><w:t>Original</w:t></w:r></mc:Choice>
                      <mc:Fallback><w:r><w:t>Fallback</w:t></w:r></mc:Fallback>
                    </mc:AlternateContent>
                  </w:sdtContent>
                </w:sdt>
                """
        };
        WordPartXml.EditBody(fixture, body => body.PrependChild(paragraph));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordParagraph control = Assert.Single(document.Paragraphs, p => p.StructuredDocumentTag?.Tag == "subject");
        Assert.Equal("Original", control.Text);

        control.Text = "Edited";

        byte[] bytes = document.ToBytes();
        using var reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal("Edited", Assert.Single(reopened.Paragraphs, p => p.StructuredDocumentTag?.Tag == "subject").Text);
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        Assert.Equal("Fallback", Assert.Single(InlineEditingXml(zip, "word/document.xml").Descendants(mc + "Fallback")).Value);
    }

    [Fact]
    public void InlineEditingRoundTrip_NestedTableHandleEditsTheTableInItsCell() {
        using var fixture = WordDocument.Create();
        fixture.AddTable(1, 1);
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        var tableNode = WordPackageView.For(document).Main!.Root.WChild("body").WChild("tbl");
        WordTableCell cell = new WordTable(document, tableNode).Rows[0].Cells[0];
        WordTable nested = cell.AddTable(1, 1);
        nested.Rows[0].Cells[0].Paragraphs[0].Text = "Original row";
        nested.AddRow().Cells[0].Paragraphs[0].Text = "Added row";

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordTable saved = Assert.Single(Assert.Single(reopened.Tables).Rows[0].Cells[0].NestedTables);
        Assert.Equal(new[] { "Original row", "Added row" }, saved.Rows.Select(row => row.Cells[0].Paragraphs[0].Text));
    }

    [Fact]
    public void InlineEditingRoundTrip_TabStopHandleSurvivesPositionEditAndPackageAccess() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Tabbed");
        WordTabStop retained = paragraph.AddTabStop(OfficeLength.Points(72));
        Assert.Single(paragraph.TabStops).Position = OfficeLength.Points(90);

        retained.Leader = WordTabLeader.Dot;

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordTabStop saved = Assert.Single(reopened.Paragraphs[0].TabStops);
        Assert.Equal(OfficeLength.Points(90), saved.Position);
        Assert.Equal(WordTabLeader.Dot, saved.Leader);
    }

    [Fact]
    public void InlineEditingRoundTrip_RemoveTextBoxPrunesOnlyTheImageInsideIt() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using var document = WordDocument.Create();
        WordTextBox box = document.AddTextBox("Remove");
        box.Paragraphs[0].AddImage(imagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        WordImage kept = document.AddParagraph("Keep").AddImage(Path.Combine(_directoryWithImages, "Kulek.jpg"),
            OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        byte[] keptBytes = kept.ToBytes();

        box.Remove();

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        ImagePart survivor = Assert.Single(reopened.MainDocumentPart!.ImageParts);
        using Stream contents = survivor.GetStream();
        using var copy = new MemoryStream();
        contents.CopyTo(copy);
        Assert.Equal(keptBytes, copy.ToArray());
    }

    [Fact]
    public void InlineEditingRoundTrip_RemoveTextBoxKeepsItsSectionBoundary() {
        using var fixture = WordDocument.Create();
        fixture.AddParagraph("First section");
        fixture.AddSection();
        fixture.AddParagraph("Second section");
        WordParagraph host = fixture.AddParagraph();
        host.AddTextBox("Remove", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        WordPartXml.EditBody(fixture, body => {
            Paragraph closing = Assert.Single(body.Elements<Paragraph>(), p => p.ParagraphProperties?.SectionProperties != null);
            // The text box host is the last paragraph added to the body.
            Paragraph boxHost = body.Elements<Paragraph>().Last();
            foreach (Run run in boxHost.Elements<Run>().ToArray()) {
                run.Remove();
                closing.AppendChild(run);
            }
            boxHost.Remove();
        });
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        Assert.Single(document.TextBoxes).Remove();

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Empty(reopened.TextBoxes);
        Assert.Equal(2, reopened.Sections.Count);
    }

    [Fact]
    public void InlineEditingRoundTrip_ExportReopenedCodeBlockKeepsTextTabsAndLineBreaks() {
        using var fixture = WordDocument.Create();
        WordPartXml.EditBody(fixture, body => body.PrependChild(new Paragraph(
            new ParagraphProperties(new ParagraphStyleId { Val = "HTMLPreformatted" }),
            new Run(new Text("alpha"), new TabChar(), new Text("beta"), new Break(),
                new Text("gamma"), new Break { Type = BreakValues.Page }, new CarriageReturn(), new Text("delta")))));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        var run = WordPackageView.For(document).Main!.Root.WChild("body").WChild("p").WChild("r");
        Assert.Equal("alpha\tbeta\ngamma\ndelta", string.Concat(run.Elements().Select(WordConverterNodes.CodeRunChildText)));

        string html = document.ToHtml();

        Assert.Contains("<pre><code>alpha\tbeta\ngamma\ndelta</code></pre>", html.Replace("\r\n", "\n"));
    }

    [Fact]
    public void InlineEditingRoundTrip_RemoveEscapedImageKeepsTheDistinctStillReferencedPart() {
        string removedPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        string keptPath = Path.Combine(_directoryWithImages, "BackgroundImage.png");
        using var fixture = WordDocument.Create();
        fixture.AddParagraph("Remove").AddImage(removedPath, OfficeLength.Pixels(25), OfficeLength.Pixels(25));
        fixture.AddParagraph("Keep").AddImage(keptPath, OfficeLength.Pixels(25), OfficeLength.Pixels(25));
        using var input = new MemoryStream();
        byte[] fixtureBytes = fixture.ToBytes();
        input.Write(fixtureBytes, 0, fixtureBytes.Length);
        using (var zip = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
            const string relationshipPath = "word/_rels/document.xml.rels";
            XDocument relationships = InlineEditingXml(zip, relationshipPath);
            var images = relationships.Root!.Elements().Where(node => ((string?)node.Attribute("Type"))?.EndsWith("/image", StringComparison.Ordinal) == true).ToArray();
            Assert.Equal(2, images.Length);
            Rename(images[0], "logo%2520.png");
            Rename(images[1], "logo%20.png");
            zip.GetEntry(relationshipPath)!.Delete();
            using Stream target = zip.CreateEntry(relationshipPath).Open();
            relationships.Save(target);

            void Rename(XElement relationship, string newName) {
                string oldTarget = (string)relationship.Attribute("Target")!;
                string oldPath = oldTarget.StartsWith("/", StringComparison.Ordinal) ? oldTarget.TrimStart('/') :
                    oldTarget.StartsWith("../", StringComparison.Ordinal) ? oldTarget.Substring(3) : "word/" + oldTarget;
                ZipArchiveEntry original = zip.GetEntry(oldPath)!;
                using (Stream source = original.Open())
                using (Stream destination = zip.CreateEntry("media/" + newName).Open()) source.CopyTo(destination);
                original.Delete();
                relationship.SetAttributeValue("Target", "/media/" + newName);
            }
        }
        input.Position = 0;
        using var document = WordDocument.Load(input);
        document.Paragraphs.First(p => p.Text == "Remove").Remove();

        byte[] bytes = document.ToBytes();
        using var output = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        Assert.Null(output.GetEntry("media/logo%2520.png"));
        using var reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(File.ReadAllBytes(keptPath), Assert.Single(reopened.Images).ToBytes());
    }

    [Fact]
    public void InlineEditingRoundTrip_ReplacingPictureClearsOldImagesFromBothCompatibilityBranches() {
        string originalPath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        string replacementPath = Path.Combine(_directoryWithImages, "Kulek.jpg");
        string textBoxImage = Path.Combine(_directoryWithImages, "BackgroundImage.png");
        using var fixture = WordDocument.Create();
        WordParagraph textBoxHost = fixture.AddParagraph();
        WordTextBox box = textBoxHost.AddTextBox("Keep this box", new WordTextBoxOptions { Wrapping = WordTextWrapping.Square });
        box.Paragraphs[0].AddImage(textBoxImage, OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        fixture.AddParagraph().AddPictureControl(originalPath, OfficeLength.Pixels(24), OfficeLength.Pixels(24), tag: "logo");
        WordPartXml.EditBody(fixture, body => {
            SdtContentRun content = Assert.Single(body.Descendants<SdtContentRun>());
            Run old = Assert.Single(content.Elements<Run>());
            var choice = new AlternateContentChoice { Requires = "w14" };
            choice.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
            var fallback = new AlternateContentFallback();
            fallback.Append(old.CloneNode(true));
            fallback.Append(new Run(new Text("Fallback note")));
            // The text box host is the first paragraph added to the body.
            Paragraph boxParagraph = body.Elements<Paragraph>().First();
            foreach (Run run in boxParagraph.Elements<Run>().ToArray()) {
                run.Remove();
                fallback.Append(run);
            }
            boxParagraph.Remove();
            old.Remove();
            choice.Append(old);
            choice.Append(new Run(new Text("Choice note")));
            content.Append(new AlternateContent(choice, fallback));
        });
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));

        Assert.Single(document.Paragraphs, p => p.PictureControl?.Tag == "logo").PictureControl!
            .Image(replacementPath, OfficeLength.Pixels(24), OfficeLength.Pixels(24));

        using var reopened = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
        MainDocumentPart saved = reopened.MainDocumentPart!;
        Assert.Equal(2, saved.ImageParts.Count());
        SdtContentRun updated = Assert.Single(saved.Document.Descendants<SdtContentRun>());
        Assert.Single(updated.Elements<Run>().SelectMany(run => run.Descendants<A.Blip>()));
        AlternateContent alternate = Assert.Single(updated.Elements<AlternateContent>());
        Assert.Equal("Choice note", Assert.Single(alternate.Elements<AlternateContentChoice>()).InnerText);
        AlternateContentFallback savedFallback = Assert.Single(alternate.Elements<AlternateContentFallback>());
        Assert.Contains("Fallback note", savedFallback.InnerText);
        Assert.Contains("Keep this box", savedFallback.InnerText);
        Assert.Single(savedFallback.Descendants<A.Blip>());
    }

    [Fact]
    public void InlineEditingRoundTrip_CloneRejectsANonImageDrawingDependencyBeforeAddingDestinationAssets() {
        string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");
        using var fixture = WordDocument.Create();
        fixture.AddParagraph("Source").AddImage(imagePath, OfficeLength.Pixels(24), OfficeLength.Pixels(24));
        fixture.AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Series", new[] { 3d }) }));
        string chartId = Assert.Single(WordPartXml.MainPart(fixture).Relationships,
            relationship => relationship.Type == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart").Id;
        var attachment = new OpenXmlUnknownElement("x", "chartAttachment", "urn:officeimo:image-review");
        attachment.SetAttribute(new OpenXmlAttribute("r", "id",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships", chartId));
        var extension = new A.BlipExtension { Uri = "{C1CF27EA-3875-491A-A9EE-4A81844536A3}" };
        extension.Append(attachment);
        WordPartXml.EditDocument(fixture, root => Assert.Single(root.Descendants<A.Blip>()).Append(new A.BlipExtensionList(extension)));
        using var source = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        using var destination = WordDocument.Create();

        Assert.Throws<InvalidOperationException>(() => Assert.Single(source.Images).Clone(destination.AddParagraph("Destination")));

        using var reopened = WordprocessingDocument.Open(new MemoryStream(destination.ToBytes()), false);
        Assert.Empty(reopened.MainDocumentPart!.ImageParts);
        Assert.Equal("Destination", reopened.MainDocumentPart.Document.Body!.InnerText);
    }
}
