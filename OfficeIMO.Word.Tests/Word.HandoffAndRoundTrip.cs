using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void HandoffAndRoundTrip_RefreshesTheDerivedGridOfALoadedTable() {
        using var fixture = WordDocument.Create();
        WordTable fixtureTable = fixture.AddTable(1, 2);
        fixtureTable.ColumnWidth = new List<WordTableWidth?> {
            WordTableWidth.Length(OfficeLength.Points(60)),
            WordTableWidth.Length(OfficeLength.Points(60))
        };
        fixtureTable.Width = WordTableWidth.Length(OfficeLength.Points(120));
        WordTextBox box = fixture.AddTextBox("Box");
        _ = fixture._wordprocessingDocument; // The text box content is reached through its SDK element.
        TextBoxContent content = box.SdkTextBoxContent();
        content.Append(fixtureTable.Xml().CloneNode(true));
        WordPartXml.EditBody(fixture, body => body.Elements<Table>().Single().Remove());

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordTable table = TextBoxTable(document);
        // Derive the grid from the current table and cell preferences before changing one cell.
        table.Width = WordTableWidth.Length(OfficeLength.Points(120));
        Assert.Equal(new[] { OfficeLength.Points(60), OfficeLength.Points(60) }, table.GridColumnWidth);
        table.Rows[0].Cells[0].Width = WordTableWidth.Length(OfficeLength.Points(90));

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordTable saved = TextBoxTable(reopened);
        Assert.Equal(WordTableWidth.Length(OfficeLength.Points(90)), saved.Rows[0].Cells[0].Width);
        Assert.Equal(new[] { OfficeLength.Points(72), OfficeLength.Points(48) }, saved.GridColumnWidth);
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(false, false)]
    public void HandoffAndRoundTrip_EquationWritesNativeTabsAndBreaks(bool simple, bool cached) {
        using var fixture = WordDocument.Create();
        var paragraph = new Paragraph();
        if (simple) {
            var field = new SimpleField { Instruction = " EQ " };
            if (cached) field.Append(new Run(new Text("Old result")));
            paragraph.Append(field);
        } else {
            paragraph.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }), new Run(new FieldCode(" EQ ")),
                new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
            if (cached) paragraph.Append(new Run(new Text("Old result")));
            paragraph.Append(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
        }
        WordPartXml.EditBody(fixture, body => body.PrependChild(paragraph));

        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        const string replacement = "Left\tRight\nBelow";
        Assert.Single(document.Equations).Text = replacement;

        byte[] bytes = document.ToBytes();
        using var reopened = WordDocument.Load(new MemoryStream(bytes));
        WordEquation equation = Assert.Single(reopened.Equations);
        Assert.Equal(replacement, equation.Text);
        Assert.Equal(" EQ ", equation.FieldInstruction);
        using var package = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Paragraph saved = Assert.Single(package.MainDocumentPart!.Document.Body!.Elements<Paragraph>());
        Assert.Single(saved.Descendants<TabChar>());
        Assert.Single(saved.Descendants<Break>());
        Assert.Equal(new[] { "Left", "Right", "Below" }, saved.Descendants<Text>().Select(text => text.Text));
    }

#if NET
    [Fact]
    public void HandoffAndRoundTrip_ListEnumerationReusesTheSdkNumberingCatalog() {
        const int listCount = 20;
        const int itemsPerList = 100;
        using var document = WordDocument.Create();
        for (int listIndex = 0; listIndex < listCount; listIndex++) {
            WordList list = document.AddListNumbered();
            for (int itemIndex = 0; itemIndex < itemsPerList; itemIndex++) {
                list.AddItem("Numbered item");
            }
        }
        document.ValidateDocument();
        // Leave the level implicit so enumeration must consult the catalog.
        WordPartXml.EditBody(document, body => {
            foreach (var level in body.Descendants<NumberingLevelReference>().ToList()) level.Remove();
        });

        long before = GC.GetAllocatedBytesForCurrentThread();
        List<WordList> lists = document.Lists;
        long allocated = GC.GetAllocatedBytesForCurrentThread() - before;

        Assert.Equal(listCount, lists.Count);
        Assert.All(lists, list => Assert.Equal(itemsPerList, list.ListItems.Count));
        Assert.True(allocated < 32 * 1024 * 1024, $"Enumerating the lists allocated {allocated:N0} bytes.");
    }
#endif

    [Fact]
    public void HandoffAndRoundTrip_DetachedPageBreakCanBeReadBeforeAttaching() {
        WordParagraph paragraph = new WordParagraph().AddBreak(WordBreakType.Page);
        Assert.Equal(WordBreakType.Page, paragraph.PageBreak?.BreakType);
        using var document = WordDocument.Create();
        document.AddParagraph(paragraph);

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordParagraph savedBreak = Assert.Single(reopened.Paragraphs, item => item.PageBreak != null);
        Assert.Equal(WordBreakType.Page, savedBreak.PageBreak?.BreakType);
    }

    [Fact]
    public void HandoffAndRoundTrip_SplitFinalSectionInheritsHeaderWithoutBodySectionProperties() {
        using var fixture = WordDocument.Create();
        _ = fixture.PageSetup.Header;
        fixture.PageSetup.GetHeader(WordHeaderFooterType.Default)!.AddParagraph("Inherited header");
        fixture.AddParagraph("First section");
        fixture.AddSection();
        fixture.AddParagraph("Final section");

        using var source = new MemoryStream();
        byte[] original = fixture.ToBytes();
        source.Write(original, 0, original.Length);
        source.Position = 0;
        using (var zip = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
            XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            ZipArchiveEntry entry = zip.GetEntry("word/document.xml")!;
            XDocument xml;
            using (Stream input = entry.Open()) xml = XDocument.Load(input);
            xml.Root!.Element(word + "body")!.Elements(word + "sectPr").Remove();
            entry.Delete();
            using Stream output = zip.CreateEntry("word/document.xml").Open();
            xml.Save(output);
        }
        source.Position = 0;
        using var document = WordDocument.Load(source);

        IReadOnlyList<WordDocument> pieces = document.SplitBySection();
        try {
            Assert.Equal(2, pieces.Count);
            using var reopened = WordDocument.Load(new MemoryStream(pieces[1].ToBytes()));
            Assert.Equal("Final section", Assert.Single(reopened.Paragraphs).Text);
            WordHeader? header = Assert.Single(reopened.Sections).PageSetup.GetHeader(WordHeaderFooterType.Default);
            Assert.NotNull(header);
            Assert.Equal("Inherited header", Assert.Single(header!.Paragraphs).Text);
        } finally {
            foreach (WordDocument piece in pieces) piece.Dispose();
        }
    }
}
