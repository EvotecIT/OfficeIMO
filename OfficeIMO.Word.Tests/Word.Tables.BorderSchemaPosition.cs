using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string TableExtensionWordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    [Theory]
#if !NETFRAMEWORK
    [InlineData(false)]
#endif
    [InlineData(true)]
    public void AddingAParagraphAndSavingKeepTheBodyExtensionSuffix(bool sdkBacking) {
        using WordDocument document = OpenWordTestDocument(sdkBacking, () => WordDocument.Create());
        WordPackageModel? model = document._ownedModel;
        Assert.Equal(sdkBacking, model == null);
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
#if !NETFRAMEWORK
    [InlineData(false, false)]
    [InlineData(true, false)]
#endif
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void NormalizeTablesForOnlineConvertsHorizontalMerges(bool header, bool sdkBacking) {
        using WordDocument author = WordDocument.Create();
        (header ? author.PageSetup.Header.AddTable(1, 2) : author.AddTable(1, 2)).SetCellText(0, 0, "Visible");
        using var input = new MemoryStream(author.ToBytes());
        using WordDocument document = OpenWordTestDocument(sdkBacking, () => WordDocument.Load(input));
        WordPackageModel? model = document._ownedModel;
        Assert.Equal(sdkBacking, model == null);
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

    private static WordDocument OpenWordTestDocument(bool sdkBacking, Func<WordDocument> open) {
        bool previous = WordDocument.DisableOwnedOpenXmlForTesting.Value;
        WordDocument.DisableOwnedOpenXmlForTesting.Value = sdkBacking;
        try {
            return open();
        } finally {
            WordDocument.DisableOwnedOpenXmlForTesting.Value = previous;
        }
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
        OpenXmlUnknownElement cellExtension = AddTableExtension(cell.SdkCell().TableCellProperties!,
            $"<w:tcBorders {w}><w:left w:val=\"double\" w:sz=\"24\" w:color=\"FF0000\"/></w:tcBorders>");
        OpenXmlUnknownElement tableExtension = AddTableExtension(table._table.TableProperties!,
            $"<w:tblBorders {w}><w:top w:val=\"double\" w:sz=\"24\"/></w:tblBorders>" +
            $"<w:tblCellMar {w}><w:top w:w=\"500\" w:type=\"dxa\"/></w:tblCellMar>" +
            $"<w:shd {w} w:val=\"pct10\" w:fill=\"00FF00\"/>");
        string cellExtensionMarkup = cellExtension.OuterXml;
        string tableExtensionMarkup = tableExtension.OuterXml;

        // Settings that only exist inside the extensions read as unset.
        Assert.Null(cell.Borders.LeftStyle);
        Assert.Null(cell.Borders.LeftColor);
        WordTableStyleDetails details = table.StyleDetails!;
        Assert.Null(details.GetBorderProperties(WordTableBorderSide.Top).Style);
        Assert.Null(details.MarginDefaultTop);
        Assert.Null(details.ShadingPattern);

        // Setting them writes the table's and cell's own elements and leaves the extensions alone.
        cell.Borders.LeftStyle = WordBorderStyle.Single;
        details.SetCustomBorders(topStyle: WordBorderStyle.Dotted);
        details.MarginDefaultTop = OfficeIMO.OfficeLength.Points(5);
        details.ShadingFillColor = OfficeIMO.OfficeColor.Parse("#0000FF");
        Assert.Equal(BorderValues.Single, cell.SdkCell().TableCellProperties!.TableCellBorders!.LeftBorder!.Val!.Value);
        Assert.Equal(BorderValues.Dotted, table._table.TableProperties!.TableBorders!.TopBorder!.Val!.Value);
        Assert.Equal("100", table._table.TableProperties.TableCellMarginDefault!.TopMargin!.Width!.Value);
        Assert.Equal("0000FF", table._table.TableProperties.GetFirstChild<Shading>()!.Fill!.Value);
        Assert.Equal(cellExtensionMarkup, cellExtension.OuterXml);
        Assert.Equal(tableExtensionMarkup, tableExtension.OuterXml);

        // Applying the table's borders copies only its own top border to the cell.
        details.ApplyBordersToAllCells();
        Assert.Equal(WordBorderStyle.Dotted, cell.Borders.TopStyle);
        Assert.Null(cell.SdkCell().TableCellProperties.TableCellBorders.BottomBorder);
    }

    [Fact]
    public void CellTextAndMergeIgnoreCellsAndRunsInsideExtensionLists() {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 2);
        WordTableCell first = table.FirstRow.FirstCell;
        WordTableCell second = table.FirstRow.LastCell;
        var extension = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:test");
        extension.InnerXml = $"<w:tc xmlns:w=\"{TableExtensionWordNamespace}\"><w:p><w:r><w:t>opaque</w:t></w:r></w:p></w:tc>";
        table.FirstRow.RowNode.InsertBefore(OfficeXmlNode.FromSdk(extension), first.CellNode.NextSibling);
        var paragraphExtension = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:test");
        paragraphExtension.InnerXml = $"<w:r xmlns:w=\"{TableExtensionWordNamespace}\"><w:t>opaque</w:t></w:r>";
        first.Paragraphs[0]._paragraph.Append(paragraphExtension);
        string originalExtension = extension.OuterXml;
        string originalParagraphExtension = paragraphExtension.OuterXml;

        table.SetCellText(0, 0, "first");
        table.SetCellText(0, 1, "second");
        first.MergeHorizontally(1, copyParagraphs: true);

        Assert.Equal(WordCellMerge.Continue, second.HorizontalMerge);
        Assert.Equal(new[] { "first", "second" }, first.Paragraphs.Select(paragraph => paragraph.Text));
        Assert.Equal(originalExtension, extension.OuterXml);
        Assert.Equal(originalParagraphExtension, paragraphExtension.OuterXml);
        Assert.Same(paragraphExtension, first.Paragraphs[0]._paragraph.LastChild);
    }

    [Fact]
    public void SavingRepairsEmptyTablesWithoutChangingAnOpaqueTable() {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        document.AddTable(0, 1);
        var extension = new OpenXmlUnknownElement("x", "extLst", "urn:officeimo:test");
        extension.InnerXml = $"<w:tbl xmlns:w=\"{TableExtensionWordNamespace}\"><w:tr/></w:tbl>";
        table._table.Append(extension);

        using var output = new MemoryStream();
        document.Save(output);
        output.Position = 0;
        using var archive = new ZipArchive(output, ZipArchiveMode.Read);
        using Stream part = archive.GetEntry("word/document.xml")!.Open();
        XNamespace w = TableExtensionWordNamespace;
        XNamespace x = "urn:officeimo:test";
        var savedBody = XDocument.Load(part).Root!.Element(w + "body")!;
        XElement savedTable = Assert.Single(savedBody.Elements(w + "tbl"));
        Assert.Single(savedTable.Elements(w + "tr"));
        XElement opaqueTable = Assert.Single(savedTable.Element(x + "extLst")!.Elements(w + "tbl"));
        Assert.Empty(Assert.Single(opaqueTable.Elements(w + "tr")).Elements());
    }

    [Fact]
    public void RejectedCellBorderEditsLeaveTheCellAsItWas() {
        using var document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1).Rows[0].Cells[0];

        Assert.ThrowsAny<ArgumentException>(() => cell.Borders.LeftStyle = (WordBorderStyle)(-1));
        Assert.ThrowsAny<ArgumentException>(() => cell.Borders.LeftSize = OfficeIMO.OfficeLength.Points(-1));
        Assert.Null(cell.SdkCell().TableCellProperties?.TableCellBorders);

        // Both a w:left and a w:start can be set; w:left comes first, as Word writes it.
        cell.Borders.StartStyle = WordBorderStyle.Single;
        cell.Borders.LeftStyle = WordBorderStyle.Dotted;
        Assert.Equal(new[] { "left", "start" }, cell.SdkCell().TableCellProperties!.TableCellBorders!.ChildElements.Select(edge => edge.LocalName));
    }
}
