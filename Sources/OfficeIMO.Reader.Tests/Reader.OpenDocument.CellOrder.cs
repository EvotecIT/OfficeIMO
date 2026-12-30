using OfficeIMO.OpenDocument;
using OfficeIMO.Reader.OpenDocument;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderOdtCellOrderTests {
    private static byte[] MixedCell(int copies = 1, int depth = 1) {
        var document = OdtDocument.Create();
        document.AddTable(1, 1).Cell(0, 0).Text = "Before";
        var text = OdfNamespaces.Text;
        var table = OdfNamespaces.Table;
        var outer = document.Package.GetXml("content.xml").Descendants(table + "table-cell").Single();
        XElement Paragraph(string value) => new XElement(text + "p", value);
        XElement Linked(string label) => new XElement(text + "p", new XElement(text + "a",
            new XAttribute(XName.Get("href", "http://www.w3.org/1999/xlink"), "https://example.invalid/" + label), label));
        XElement nested = Linked("Left");
        for (int i = 0; i < depth; i++) {
            nested = new XElement(table + "table", new XElement(table + "table-row",
                new XAttribute(table + "number-rows-repeated", copies),
                new XElement(table + "table-cell", nested), new XElement(table + "table-cell", Paragraph("Right"))));
        }
        outer.Add(new XElement(text + "list", new XElement(text + "list-item", Linked("Item"))),
            new XElement(text + "section", new XAttribute(text + "name", "Details"), Paragraph("Section"), nested),
            Paragraph("After"));
        document.Package.MarkXmlDirty("content.xml");
        return document.ToBytes();
    }

    [Fact]
    public void CellAllowanceCountsNormalizedText() {
        var document = OdtDocument.Create();
        document.AddTable(1, 1).Cell(0, 0).Text = "placeholder";
        var paragraph = document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "p").Single();
        var options = new ReaderOpenDocumentOptions { MaxExtractedCharacters = 3 };
        paragraph.Value = "  a  b  ";
        Assert.Equal("a b", document.ReadDocument(formatOptions: options).Tables.Single().Rows.Single().Single());
        paragraph.Value = "a bc";
        var error = Assert.Throws<OfficeLimitExceededException>(() => document.ReadDocument(formatOptions: options));
        Assert.Equal("OpenDocument.MaxExtractedCharacters", error.LimitName);
    }

    [Fact]
    public void BodyAndHeaderSharePaddedCellAllowance() {
        var document = OdtDocument.Create();
        document.AddTable(1, 1).Cell(0, 0).Text = "first";
        var table = OdfNamespaces.Table;
        var body = document.Package.GetXml("content.xml").Descendants(table + "table").Single();
        body.Descendants(table + "table-cell").Single().SetAttributeValue(table + "number-columns-repeated", 250);
        body.Add(new XElement(table + "table-row", new XAttribute(table + "number-rows-repeated", 1999),
            new XElement(table + "table-cell", new XElement(OdfNamespaces.Text + "p", "last"))));
        document.PageLayout.Header.AddParagraph("Header");
        var header = new XElement(body);
        document.Package.GetXml("styles.xml").Descendants(OdfNamespaces.Style + "header").Single().Add(header);
        var options = new ReaderOptions { MaxChars = 1000000 };
        var result = document.ReadDocument(options: options);
        Assert.Equal("last", result.Tables.Last().Rows.Last().First());
        Assert.Equal(string.Empty, result.Tables.Last().Rows.Last().Last());

        header.Descendants(table + "table-cell").First().SetAttributeValue(table + "number-columns-repeated", 251);
        var error = Assert.Throws<OfficeLimitExceededException>(() => document.ReadDocument(options: options));
        Assert.Equal("OpenDocument.MaxTableCells", error.LimitName);
    }

    [Fact]
    public void MixedCellKeepsOrderAndNestedRowBoundaries() {
        var reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();
        var chunk = Assert.Single(reader.Enumerate(MixedCell(2), "mixed.odt"));
        const string expected = "Before\nItem\nSection\nLeft\tRight\nLeft\tRight\nAfter";
        Assert.Equal(expected, chunk.Tables!.Single().Rows.Single().Single());
        Assert.Equal(expected, chunk.Text);
    }

    [Fact]
    public void NestedRowTruncationIsVisibleOnTheParentTable() {
        var reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();
        var chunk = Assert.Single(reader.Enumerate(MixedCell(2), "mixed.odt", new ReaderOptions { MaxTableRows = 1 }));
        Assert.True(chunk.Tables!.Single().Truncated);
        Assert.Equal("Before\nItem\nSection\nLeft\tRight\nAfter", chunk.Text);
        Assert.Contains(chunk.Warnings!, warning => warning.Contains("MaxTableRows"));
    }

    [Fact]
    public void RichCellLinksFollowTheSameReadingOrder() {
        var reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler().Build();
        var result = reader.ReadDocument(MixedCell(), "mixed.odt",
            new ReaderOptions { Inspection = new ReaderInspectionOptions { IncludeContentSafety = false } });
        Assert.Equal(new[] { "https://example.invalid/Item", "https://example.invalid/Left" },
            result.Links.Select(link => link.Uri));
    }

    [Theory]
    [InlineData(2, 1, 35, "OpenDocument.MaxExtractedCharacters")]
    [InlineData(1, 33, 1000000, "OpenDocument.MaxTableDepth")]
    [InlineData(200, 3, 16000000, "OpenDocument.MaxTableCells")]
    public void NestedExpansionIsBounded(int copies, int depth, long limit, string name) {
        var reader = new OfficeDocumentReaderBuilder().AddOpenDocumentHandler(
            new ReaderOpenDocumentOptions { MaxExtractedCharacters = limit }).Build();
        var bytes = MixedCell(copies, depth);
        var error = Assert.Throws<OfficeLimitExceededException>(() => reader.Enumerate(bytes, "mixed.odt").ToArray());
        Assert.Equal(name, error.LimitName);
    }
}
