using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string TableExtensionWordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string TableExtensionCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    [Fact]
    public void AddingAParagraphAndSavingKeepTheBodyExtensionSuffix() {
        using WordDocument document = WordDocument.Create();
        WordPackageModel? model = document._ownedModel;
        Assert.NotNull(model);
        OfficeXmlNode body = WordPackageView.For(document).Main!.Root.WChild("body");
        body.Append(body.CreateElement(WordXml.W, "extLst"));
        body.Append(body.CreateElement(WordXml.W, "extLst"));

        document.AddParagraph("Body text");
        byte[] bytes = document.ToBytes();

        Assert.Same(model, document._ownedModel);
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        using Stream xml = zip.GetEntry("word/document.xml")!.Open();
        XNamespace w = TableExtensionWordNamespace;
        XElement[] blocks = XElement.Load(xml).Element(w + "body")!.Elements().ToArray();
        XElement[] suffix = blocks.Skip(blocks.Length - 4).ToArray();
        Assert.Equal(new[] { "p", "sectPr", "extLst", "extLst" }, suffix.Select(element => element.Name.LocalName));
        Assert.Equal("Body text", suffix[0].Value);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NormalizeTablesForOnlineConvertsHorizontalMerges(bool header) {
        using WordDocument author = WordDocument.Create();
        (header ? author.PageSetup.Header.AddTable(1, 2) : author.AddTable(1, 2)).SetCellText(0, 0, "Visible");
        using var input = new MemoryStream(author.ToBytes());
        using WordDocument document = WordDocument.Load(input);
        WordPackageModel? model = document._ownedModel;
        Assert.NotNull(model);
        WordPartView main = WordPackageView.For(document).Main!;
        OfficeXmlNode story = header ? main.FirstPart(WordPackageView.HeaderRelationshipType)!.Root : main.Root.WChild("body");
        OfficeXmlNode table = story.WChild("tbl");
        OfficeXmlNode width = table.WChild("tblPr").WChild("tblW");
        width.SetAttribute(WordXml.W, "type", "pct");
        width.SetAttribute(WordXml.W, "w", "5000");
        table.WChild("tblGrid").Remove();
        OfficeXmlNode row = table.WChild("tr");
        OfficeXmlNode[] cells = row.WElements("tc").ToArray();
        cells[0].WChild("tcPr").GetOrAddChild(WordXml.W, "hMerge", WTcPrView.Order).SetAttribute(WordXml.W, "val", "restart");
        cells[1].WChild("tcPr").GetOrAddChild(WordXml.W, "hMerge", WTcPrView.Order).SetAttribute(WordXml.W, "val", "continue");

        document.NormalizeTablesForOnline();

        Assert.Same(model, document._ownedModel);
        OfficeXmlNode merged = Assert.Single(row.WElements("tc"));
        Assert.Equal("2", merged.WChild("tcPr").WChild("gridSpan").WVal());
        Assert.False(merged.WChild("tcPr").WChild("hMerge").Exists);
        Assert.Equal("Visible", merged.InnerText);
        Assert.Equal(2, table.WChild("tblGrid").WElements("gridCol").Count());
    }

    [Fact]
    public void RemovingAVerticalMergeAnchorTransfersItsCompatibilityMarkup() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 1);
        WordTableCell anchor = table.Rows[0].FirstCell;
        WordTableCell continuation = table.Rows[table.Rows.Count - 1].FirstCell;
        anchor.VerticalMerge = WordCellMerge.Restart;
        continuation.VerticalMerge = WordCellMerge.Continue;
        anchor.Paragraphs[0].Text = "Anchor";
        continuation.Paragraphs[0].Text = "Placeholder";

        var choice = new AlternateContentChoice(new Paragraph(new Run(new Text("Choice")))) { Requires = "w14" };
        choice.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
        using WordDocument edited = WordPackageXml.EditSavedAndLoad(document, package => {
            TableCell[] cells = package.MainDocumentPart!.Document!.Body!.Descendants<TableCell>().ToArray();
            cells[0].Append(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!--Anchor comment-->"));
            cells[0].Append(new OpenXmlMiscNode(System.Xml.XmlNodeType.ProcessingInstruction, "<?anchor instruction?>"));
            cells[0].Append(new AlternateContent(choice, new AlternateContentFallback(new Paragraph(new Run(new Text("Fallback"))))));
            cells[0].Append(Extension("Anchor payload"));
            cells[1].Append(new OpenXmlMiscNode(System.Xml.XmlNodeType.Comment, "<!--Placeholder comment-->"));
            cells[1].Append(Extension("Placeholder payload"));
        });

        Assert.Single(edited.Tables).Rows[0].Remove();

        XNamespace w = TableExtensionWordNamespace;
        XNamespace mc = TableExtensionCompatibilityNamespace;
        XNamespace x = "urn:officeimo:test";
        XElement cell = Assert.Single(ReopenTableTestBody(edited).Descendants(w + "tc"));
        Assert.Equal("restart", (string?)cell.Element(w + "tcPr")?.Element(w + "vMerge")?.Attribute(w + "val"));
        Assert.Equal("Anchor", Assert.Single(cell.Elements(w + "p")).Value);
        Assert.Equal("Anchor comment", Assert.Single(cell.Nodes().OfType<XComment>()).Value);
        Assert.Equal("instruction", Assert.Single(cell.Nodes().OfType<XProcessingInstruction>()).Data);
        XElement alternate = Assert.Single(cell.Elements(mc + "AlternateContent"));
        Assert.Equal("Choice", alternate.Element(mc + "Choice")?.Value);
        Assert.Equal("Fallback", alternate.Element(mc + "Fallback")?.Value);
        XElement extension = Assert.Single(cell.Elements(x + "extLst"));
        Assert.Equal("Anchor payload", extension.Element(x + "payload")?.Value);
        Assert.Same(extension, cell.Elements().Last());

        static OpenXmlUnknownElement Extension(string payload) =>
            new("x", "extLst", "urn:officeimo:test") {
                InnerXml = $"<x:payload xmlns:x=\"urn:officeimo:test\">{payload}</x:payload>"
            };
    }

    [Fact]
    public void NormalizingAnIncompleteGridKeepsAnAuthoredWidthWithoutACellPreference() {
        using WordDocument author = WordDocument.Create();
        author.AddTable(1, 3).SetCellText(0, 0, "Visible");
        using var input = new MemoryStream(author.ToBytes());
        using WordDocument document = WordDocument.Load(input);
        WordPackageModel? model = document._ownedModel;
        Assert.NotNull(model);
        OfficeXmlNode table = WordPackageView.For(document).Main!.Root.WChild("body").WChild("tbl");
        OfficeXmlNode[] columns = table.WChild("tblGrid").WElements("gridCol").ToArray();
        columns[1].SetAttribute(WordXml.W, "w", "4000");
        columns[2].SetAttribute(WordXml.W, "w", "0");
        OfficeXmlNode[] cells = table.WChild("tr").WElements("tc").ToArray();
        cells[0].WChild("tcPr").WChild("tcW").SetAttribute(WordXml.W, "w", "1500");
        cells[1].WChild("tcPr").WChild("tcW").Remove();
        cells[2].WChild("tcPr").WChild("tcW").Remove();

        document.NormalizeTablesForOnline();
        Assert.Same(model, document._ownedModel);

        XNamespace w = TableExtensionWordNamespace;
        XElement grid = Assert.Single(ReopenTableTestBody(document).Descendants(w + "tblGrid"));
        Assert.Equal(new[] { 1500, 4000, 1 }, grid.Elements(w + "gridCol").Select(column => (int)column.Attribute(w + "w")!));
    }

    private static XElement ReopenTableTestBody(WordDocument document) {
        using var output = new MemoryStream(document.ToBytes());
        using var archive = new ZipArchive(output, ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("word/document.xml")!.Open();
        XNamespace w = TableExtensionWordNamespace;
        return XDocument.Load(part).Root!.Element(w + "body")!;
    }

    private static OpenXmlUnknownElement AddTableExtension(OpenXmlElement parent, string innerXml) {
        var extension = new OpenXmlUnknownElement("x", "tableExtension", "urn:officeimo:test");
        extension.InnerXml = innerXml;
        parent.AppendChild(extension);
        return extension;
    }

    [Fact]
    public void TableAndCellSettingsInsideExtensionMarkupAreNotTheTables() {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.AddTableCellProperties();
        string w = $"xmlns:w=\"{TableExtensionWordNamespace}\"";
        cell.Edit(markup => AddTableExtension(markup.TableCellProperties!,
            $"<w:tcBorders {w}><w:left w:val=\"double\" w:sz=\"24\" w:color=\"FF0000\"/></w:tcBorders>"));
        table.Edit(markup => AddTableExtension(markup.TableProperties!,
            $"<w:tblBorders {w}><w:top w:val=\"double\" w:sz=\"24\"/></w:tblBorders>" +
            $"<w:tblCellMar {w}><w:top w:w=\"500\" w:type=\"dxa\"/></w:tblCellMar>" +
            $"<w:shd {w} w:val=\"pct10\" w:fill=\"00FF00\"/>"));
        string cellExtensionMarkup = TableExtensionIn(cell.Xml().TableCellProperties!).OuterXml;
        string tableExtensionMarkup = TableExtensionIn(table.Xml().TableProperties!).OuterXml;

        // Settings that only exist inside the extensions read as unset.
        Assert.Null(cell.Borders.LeftStyle);
        Assert.Null(cell.Borders.LeftColor);
        WordTableStyleDetails details = table.StyleDetails!;
        Assert.Null(details.GetBorderProperties(WordTableBorderSide.Top).Style);
        Assert.Null(details.MarginDefaultTop);
        Assert.Null(details.ShadingPattern);

        // Setting them writes the table's and cell's own elements and leaves the extensions alone.
        cell.Borders.LeftStyle = WordBorderStyle.Single;
        details.CustomBorders(topStyle: WordBorderStyle.Dotted);
        details.MarginDefaultTop = OfficeIMO.OfficeLength.Points(5);
        details.ShadingFillColor = OfficeIMO.OfficeColor.Parse("#0000FF");
        TableCellProperties cellProperties = cell.Xml().TableCellProperties!;
        TableProperties tableProperties = table.Xml().TableProperties!;
        Assert.Equal(BorderValues.Single, cellProperties.TableCellBorders!.LeftBorder!.Val!.Value);
        Assert.Equal(BorderValues.Dotted, tableProperties.TableBorders!.TopBorder!.Val!.Value);
        Assert.Equal("100", tableProperties.TableCellMarginDefault!.TopMargin!.Width!.Value);
        Assert.Equal("0000FF", tableProperties.GetFirstChild<Shading>()!.Fill!.Value);
        Assert.Equal(cellExtensionMarkup, TableExtensionIn(cellProperties).OuterXml);
        Assert.Equal(tableExtensionMarkup, TableExtensionIn(tableProperties).OuterXml);

        // Applying the table's borders copies only its own top border to the cell.
        details.ApplyBordersToAllCells();
        Assert.Equal(WordBorderStyle.Dotted, cell.Borders.TopStyle);
        Assert.Null(cell.Xml().TableCellProperties!.TableCellBorders!.BottomBorder);

        static OpenXmlUnknownElement TableExtensionIn(OpenXmlElement parent) =>
            Assert.Single(parent.Elements<OpenXmlUnknownElement>(), element => element.LocalName == "tableExtension");
    }

    [Fact]
    public void CellTextAndMergeIgnoreCellsAndRunsInsideExtensionLists() {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 2);
        WordTableCell first = table.Rows[0].FirstCell;
        WordTableCell second = table.Rows[0].LastCell;
        var extension = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:test");
        extension.InnerXml = $"<w:tc xmlns:w=\"{TableExtensionWordNamespace}\"><w:p><w:r><w:t>opaque</w:t></w:r></w:p></w:tc>";
        table.Rows[0].RowNode.InsertBefore(WordNodeXml.Node(extension), first.CellNode.NextSibling);
        var paragraphExtension = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:test");
        paragraphExtension.InnerXml = $"<w:r xmlns:w=\"{TableExtensionWordNamespace}\"><w:t>opaque</w:t></w:r>";
        first.Paragraphs[0].Edit(markup => markup.Append(paragraphExtension));
        string originalExtension = extension.OuterXml;
        string originalParagraphExtension = first.Paragraphs[0].Xml().LastChild!.OuterXml;

        table.SetCellText(0, 0, "first");
        table.SetCellText(0, 1, "second");
        first.MergeHorizontally(1, copyParagraphs: true);

        Assert.Equal(WordCellMerge.Continue, second.HorizontalMerge);
        Assert.Equal(new[] { "first", "second" }, first.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.Equal(originalExtension, extension.OuterXml);
        OpenXmlElement lastParagraphChild = first.Paragraphs[0].Xml().LastChild!;
        Assert.Equal("extLst", lastParagraphChild.LocalName);
        Assert.Equal(originalParagraphExtension, lastParagraphChild.OuterXml);
    }

    [Theory]
    [InlineData("extLst")]
    [InlineData("vendorWrapper")]
    public void SavingRepairsEmptyTablesWithoutChangingAnOpaqueTable(string localName) {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        document.AddTable(0, 1);
        var extension = new OpenXmlUnknownElement("x", localName, "urn:officeimo:test");
        extension.InnerXml = $"<w:tbl xmlns:w=\"{TableExtensionWordNamespace}\"><w:tr/></w:tbl>";
        table.Edit(markup => markup.Append(extension));

        XNamespace w = TableExtensionWordNamespace;
        XNamespace x = "urn:officeimo:test";
        XElement savedBody = ReopenTableTestBody(document);
        XElement savedTable = Assert.Single(savedBody.Elements(w + "tbl"));
        Assert.Single(savedTable.Elements(w + "tr"));
        XElement opaqueTable = Assert.Single(savedTable.Element(x + localName)!.Elements(w + "tbl"));
        Assert.Empty(Assert.Single(opaqueTable.Elements(w + "tr")).Elements());
    }

    [Fact]
    public void SavingRepairsOnlyTheSelectedTableCompatibilityBranch() {
        using WordDocument document = WordDocument.Create();
        document.AddTable(1, 1);
        var choice = new AlternateContentChoice(new Table(new TableRow())) { Requires = "w14" };
        choice.AddNamespaceDeclaration("w14", "http://schemas.microsoft.com/office/word/2010/wordml");
        var alternate = new AlternateContent(choice, new AlternateContentFallback(new Table(new TableRow())));
        WordPartXml.EditBody(document, body => body.InsertBefore(alternate, body.GetFirstChild<SectionProperties>()));

        XNamespace w = TableExtensionWordNamespace;
        XNamespace mc = TableExtensionCompatibilityNamespace;
        XElement saved = Assert.Single(ReopenTableTestBody(document).Elements(mc + "AlternateContent"));
        Assert.Empty(saved.Element(mc + "Choice")!.Elements(w + "tbl"));
        XElement fallback = Assert.Single(saved.Element(mc + "Fallback")!.Elements(w + "tbl"));
        Assert.Empty(Assert.Single(fallback.Elements(w + "tr")).Elements());
    }

    [Fact]
    public void SavingRepairsAnEmptyTableInAVmlLineTextBox() {
        using WordDocument document = WordDocument.Create();
        var textBox = new TextBoxContent(new Table(new TableRow()), new Paragraph(new Run(new Text("Kept text"))));
        document.AddParagraph().Edit(markup => markup.Append(new Run(new Picture(new V.Line(new V.TextBox(textBox))))));

        XNamespace w = TableExtensionWordNamespace;
        XElement saved = Assert.Single(ReopenTableTestBody(document).Descendants(w + "txbxContent"));
        Assert.Empty(saved.Elements(w + "tbl"));
        Assert.Equal("Kept text", saved.Value);
    }

    [Fact]
    public void MergeEditedThroughAVmlTextBoxTableIsNormalizedOnSave() {
        byte[] stored = CreateVmlTextBoxTableFixture(merged: false);
        using (WordDocument document = WordDocument.Load(new MemoryStream(stored))) {
            WordTable table = Assert.Single(document.TextBoxes[0].Elements.OfType<WordTable>());
            table.Rows[0].Cells[0].HorizontalMerge = WordCellMerge.Restart;
            table.Rows[0].Cells[1].HorizontalMerge = WordCellMerge.Continue;

            XNamespace w = TableExtensionWordNamespace;
            XElement saved = Assert.Single(ReopenTableTestBody(document).Descendants(w + "txbxContent")).Element(w + "tbl")!;
            Assert.Empty(saved.Descendants(w + "hMerge"));
            Assert.Equal("2", Assert.Single(saved.Descendants(w + "gridSpan")).Attribute(w + "val")?.Value);
        }

        // Reading the same kind of table and editing something else keeps the stored merge.
        stored = CreateVmlTextBoxTableFixture(merged: true);
        using (WordDocument document = WordDocument.Load(new MemoryStream(stored))) {
            Assert.Single(document.TextBoxes[0].Elements.OfType<WordTable>()).Rows[0].Cells.ToList();
            document.AddParagraph("Unrelated");

            XNamespace w = TableExtensionWordNamespace;
            XElement saved = Assert.Single(ReopenTableTestBody(document).Descendants(w + "txbxContent")).Element(w + "tbl")!;
            Assert.Equal(2, saved.Descendants(w + "hMerge").Count());
        }
    }

    [Fact]
    public void MergeEditedThroughATextBoxTableMovedIntoAHeaderIsNormalizedOnSave() {
        byte[] stored = CreateVmlTextBoxTableFixture(merged: false);
        using WordDocument document = WordDocument.Load(new MemoryStream(stored));
        WordTable table = Assert.Single(document.TextBoxes[0].Elements.OfType<WordTable>());
        WordParagraph holder = document.Paragraphs.First(paragraph => paragraph.Xml().Descendants<V.TextBox>().Any());
        WordParagraph headerParagraph = document.PageSetup.Header!.AddParagraph("Header");

        holder.Remove();
        headerParagraph.AddParagraph(holder);
        table.Rows[0].Cells[0].HorizontalMerge = WordCellMerge.Restart;
        table.Rows[0].Cells[1].HorizontalMerge = WordCellMerge.Continue;

        using var output = new MemoryStream(document.ToBytes());
        using var archive = new ZipArchive(output, ZipArchiveMode.Read);
        XNamespace w = TableExtensionWordNamespace;
        XElement saved = archive.Entries.Where(entry => entry.FullName.StartsWith("word/header", StringComparison.Ordinal))
            .Select(entry => { using Stream part = entry.Open(); return XDocument.Load(part).Root!; })
            .SelectMany(root => root.Descendants(w + "txbxContent")).Single().Element(w + "tbl")!;
        Assert.Empty(saved.Descendants(w + "hMerge"));
        Assert.Equal("2", Assert.Single(saved.Descendants(w + "gridSpan")).Attribute(w + "val")?.Value);
    }

    private static byte[] CreateVmlTextBoxTableFixture(bool merged) {
        using WordDocument document = WordDocument.Create();
        TableCell Cell(MergedCellValues? merge) {
            var properties = new TableCellProperties(new TableCellWidth { Width = "2400", Type = TableWidthUnitValues.Dxa });
            if (merge != null) properties.Append(new HorizontalMerge { Val = merge });
            return new TableCell(properties, new Paragraph(new Run(new Text("Cell"))));
        }
        var table = new Table(new TableProperties(new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto }),
            new TableGrid(new GridColumn { Width = "2400" }, new GridColumn { Width = "2400" }),
            new TableRow(Cell(merged ? MergedCellValues.Restart : null), Cell(merged ? MergedCellValues.Continue : null)));
        var textBox = new TextBoxContent(table, new Paragraph(new Run(new Text("Box text"))));
        document.AddParagraph().Edit(markup => markup.Append(new Run(new Picture(
            new V.Shape(new V.TextBox(textBox)) { Id = "TextBox1", Style = "width:240pt;height:72pt" }))));
        return document.ToBytes();
    }

    [Fact]
    public void RejectedCellBorderEditsLeaveTheCellAsItWas() {
        using var document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];

        Assert.ThrowsAny<ArgumentException>(() => cell.Borders.LeftStyle = (WordBorderStyle)(-1));
        Assert.ThrowsAny<ArgumentException>(() => cell.Borders.LeftSize = OfficeIMO.OfficeLength.Points(-1));
        Assert.Null(cell.Xml().TableCellProperties?.TableCellBorders);

        // Both a w:left and a w:start can be set; w:left comes first, as Word writes it.
        cell.Borders.StartStyle = WordBorderStyle.Single;
        cell.Borders.LeftStyle = WordBorderStyle.Dotted;
        Assert.Equal(new[] { "left", "start" }, cell.Xml().TableCellProperties!.TableCellBorders!.ChildElements.Select(edge => edge.LocalName));
    }
}
