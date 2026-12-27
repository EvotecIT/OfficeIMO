using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;
using static OfficeIMO.OpenDocument.Converters.Tests.OpenDocumentPageLayoutTests;

namespace OfficeIMO.OpenDocument.Converters.Tests;

/// <summary>Looks that LibreOffice files keep in styles, templates and frames, after conversion to Office files.</summary>
public sealed class OpenDocumentImportedLookTests {
    private static readonly byte[] Picture = OfficePngWriter.Encode(new OfficeRasterImage(4, 3, OfficeColor.Red));

    [Fact]
    public void SpreadsheetCellsKeepOutlinesDirectionFormattedTextAndPictures() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data");
        Fill(source, "content.xml", "automatic-styles", """
            <style:style style:name="Framed" style:family="table-cell"><style:table-cell-properties fo:border="1pt solid #FF0000" fo:border-left="none" style:rotation-angle="45"/></style:style>
            <style:style style:name="Loud" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#0000FF"/></style:style>
            """);
        Fill(source, "content.xml", "spreadsheet", """
            <table:table table:name="Data"><table:table-column/><table:table-row>
            <table:table-cell table:style-name="Framed" table:number-columns-spanned="2"><text:p>Merged</text:p></table:table-cell><table:covered-table-cell/>
            <table:table-cell office:value-type="string"><text:p>Plain <text:span text:style-name="Loud">loud</text:span></text:p><draw:frame svg:width="2cm" svg:height="1cm" svg:x="1cm" svg:y="1cm"><draw:image xlink:href="Pictures/a.png"/></draw:frame></table:table-cell>
            </table:table-row></table:table>
            """);
        source.Package.AddOrReplaceEntry("Pictures/a.png", Picture, "image/png");

        using ExcelDocument workbook = source.ConvertToExcelWithEvidence().Value;
        byte[] saved = workbook.ToBytes();

        string styles = PartText(saved, "xl/styles.xml");
        Assert.Contains("textRotation=\"45\"", styles);
        XElement[] borders = XElement.Parse(styles).Descendants().Where(element => element.Name.LocalName == "border").ToArray();
        // The right side of the outline is on the second cell of the merged area.
        Assert.Contains(borders, border => Sides(border).SequenceEqual(new[] { "right", "top", "bottom" }) || Sides(border).SequenceEqual(new[] { "top", "bottom" }));
        Assert.Contains(borders, border => Sides(border).Contains("right"));
        Assert.DoesNotContain(borders, border => Sides(border).Contains("left"));
        Assert.Single(workbook["Data"].Images);
        XElement[] texts = new[] { "xl/sharedStrings.xml", "xl/worksheets/sheet1.xml" }.SelectMany(part => XElement.Parse(PartText(saved, part)).Descendants()).ToArray();
        XElement loud = Assert.Single(texts, element => element.Name.LocalName == "r" && element.Value == "loud");
        Assert.Contains(loud.Descendants(), element => element.Name.LocalName == "b");

        static IEnumerable<string> Sides(XElement border) => border.Elements().Where(side => side.Attribute("style") != null).Select(side => side.Name.LocalName);
    }

    [Fact]
    public void SheetConditionsUseTheirNamedStyle() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data").Cell(0, 0).Number(5);
        source.GetSheet("Data")!.Cell(1, 0).Number(1);
        OdfStyle high = source.Styles.CreateNamed("High", OdfStyleFamily.TableCell);
        high.Element.Add(new XElement(OdfNamespaces.Style + "table-cell-properties", new XAttribute(OdfNamespaces.Fo + "background-color", "#00FF00")));
        OdfStyle low = source.Styles.CreateNamed("Low", OdfStyleFamily.TableCell);
        low.Element.Add(new XElement(OdfNamespaces.Style + "table-cell-properties", new XAttribute(OdfNamespaces.Fo + "background-color", "#FF0000")));
        XNamespace calc = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Single().Add(new XElement(calc + "conditional-formats",
            new XElement(calc + "conditional-format", new XAttribute(calc + "target-range-address", "Data.A1:Data.A2"),
                new XElement(calc + "condition", new XAttribute(calc + "apply-style-name", "High"), new XAttribute(calc + "value", ">3"), new XAttribute(calc + "base-cell-address", "Data.A1")),
                new XElement(calc + "condition", new XAttribute(calc + "apply-style-name", "Low"), new XAttribute(calc + "value", ">0"), new XAttribute(calc + "base-cell-address", "Data.A1")))));
        source.Package.MarkXmlDirty("content.xml");

        using ExcelDocument workbook = source.ConvertToExcelWithEvidence().Value;
        byte[] saved = workbook.ToBytes();

        // The first condition that holds gives the look, so it is the first rule too.
        XElement[] rules = XElement.Parse(PartText(saved, "xl/worksheets/sheet1.xml")).Descendants().Where(element => element.Name.LocalName == "cfRule")
            .OrderBy(rule => (int)rule.Attribute("priority")!).ToArray();
        Assert.All(rules, rule => Assert.Equal("A1:A2", (string?)rule.Parent!.Attribute("sqref")));
        Assert.All(rules, rule => Assert.Equal("greaterThan", (string?)rule.Attribute("operator")));
        Assert.Equal(new[] { "3", "0" }, rules.Select(rule => rule.Value));
        XElement[] looks = XElement.Parse(PartText(saved, "xl/styles.xml")).Descendants().Where(element => element.Name.LocalName == "dxf").ToArray();
        Assert.Contains("00FF00", looks[(int)rules[0].Attribute("dxfId")!].ToString());
        Assert.Contains("FF0000", looks[(int)rules[1].Attribute("dxfId")!].ToString());
    }

    [Fact]
    public void TextBoxesPageColorsHeadingsAndLinksOfTextFilesReachWordAndPdf() {
        OdtDocument source = Text("""
            <style:style style:name="Box" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#FFFF00" fo:border="1pt solid #FF0000" fo:padding="0.1cm" style:wrap="none" style:vertical-pos="from-top" style:horizontal-pos="from-left" style:vertical-rel="paragraph" style:horizontal-rel="paragraph"/></style:style>
            """, """
            <text:h text:outline-level="1">Heading</text:h>
            <text:p><draw:frame draw:style-name="Box" text:anchor-type="paragraph" svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="3cm"><draw:text-box><text:p>Boxed</text:p>
            <table:table><table:table-column/><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table></draw:text-box></draw:frame>Beside <text:a xlink:href="https://example.org/">link</text:a></text:p>
            """);
        Fill(source, "styles.xml", "automatic-styles", """<style:page-layout style:name="Night"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" draw:fill="solid" draw:fill-color="#000000" fo:background-color="#000000"/></style:page-layout>""");
        Fill(source, "styles.xml", "master-styles", """<style:master-page style:name="Standard" style:page-layout-name="Night"/>""");

        using WordDocument word = source.ConvertToWordWithEvidence().Value;
        string xml = PartText(word.ToBytes(), "word/document.xml");
        XElement body = XElement.Parse(xml);

        XElement box = body.Descendants().First(element => element.Name.LocalName == "txbxContent");
        Assert.Contains("Boxed", box.Value);
        Assert.Contains(box.Elements(), element => element.Name.LocalName == "tbl");
        Assert.Contains(body.Descendants(), element => element.Name.LocalName == "srgbClr" && (string?)element.Attribute("val") == "FFFF00");
        Assert.Contains(body.Descendants(), element => element.Name.LocalName == "background" && element.Attributes().Any(attribute => attribute.Value == "000000"));
        Assert.Contains("000080", xml);
        string text = Flat(Export(source.ToPdf(null, out _)).ExtractText());
        Assert.Contains("Boxed", text);
        Assert.Contains("Cell", text);
    }

    [Fact]
    public void PresentationTablesLinksAndBulletsLookAsInLibreOffice() {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide("One");
        XElement page = source.GetXml("content.xml").Descendants(OdfNamespaces.Draw + "page").Single();
        Fill(source, "styles.xml", "styles", """
            <style:style style:name="Head" style:family="table-cell"><loext:graphic-properties draw:fill="solid" draw:fill-color="#003366" draw:textarea-vertical-align="middle"/></style:style>
            <style:style style:name="Band" style:family="table-cell"><loext:graphic-properties draw:fill="solid" draw:fill-color="#CCDDEE"/></style:style>
            <style:style style:name="Body" style:family="table-cell"><loext:graphic-properties draw:fill="solid" draw:fill-color="#EEEEEE"/></style:style>
            <table:table-template table:name="plain"><table:first-row table:style-name="Head"/><table:body table:style-name="Body"/><table:odd-rows table:style-name="Band"/></table:table-template>
            """);
        Fill(source, "content.xml", "automatic-styles", """
            <style:style style:name="Red" style:family="table-cell"><loext:graphic-properties draw:fill-color="#FF0000"/></style:style>
            <style:style style:name="Black" style:family="text"><style:text-properties fo:color="#000000"/></style:style>
            <text:list-style style:name="L"><text:list-level-style-bullet text:level="1" text:bullet-char="●"><style:list-level-properties text:min-label-width="0.9cm"/><style:text-properties fo:font-family="StarSymbol" fo:font-size="45%"/></text:list-level-style-bullet></text:list-style>
            """);
        page.Remove();
        Fill(source, "content.xml", "presentation", """
            <draw:page draw:name="One"><draw:frame svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="3cm">
            <table:table table:template-name="plain" table:use-first-row-styles="true" table:use-banding-rows-styles="true"><table:table-column/>
            <table:table-row><table:table-cell><text:p>Head<text:span text:style-name="Black">own</text:span></text:p></table:table-cell></table:table-row>
            <table:table-row table:number-rows-repeated="2"><table:table-cell><text:p>Band</text:p></table:table-cell></table:table-row>
            <table:table-row><table:table-cell table:style-name="Red"><text:p>Own</text:p></table:table-cell></table:table-row></table:table>
            <draw:image xlink:href="Pictures/a.png"/></draw:frame>
            <draw:frame svg:x="1cm" svg:y="6cm" svg:width="8cm" svg:height="3cm"><draw:text-box><text:list text:style-name="L"><text:list-item><text:p><text:a xlink:href="https://example.org/">link</text:a></text:p></text:list-item></text:list></draw:text-box></draw:frame></draw:page>
            """);
        source.Package.AddOrReplaceEntry("Pictures/a.png", Picture, "image/png");

        using PowerPointDocument deck = source.ConvertToPowerPointWithEvidence().Value;

        Assert.DoesNotContain(deck.Slides[0].Shapes, shape => shape is PowerPointImage);
        PowerPointTable table = Assert.Single(deck.Slides[0].Tables);
        Assert.Equal(new[] { "003366", "CCDDEE", "EEEEEE", "FF0000" }, Enumerable.Range(0, 4).Select(row => table.GetCell(row, 0).FillColor!.Value.ToRgbHex()));
        Assert.Equal(OfficeTextVerticalAlignment.Center, table.GetCell(0, 0).VerticalAlignment);
        Assert.Equal(new OfficeColor?[] { OfficeColor.White, OfficeColor.Black }, table.GetCell(0, 0).Paragraphs[0].Runs.Select(run => run.Color));
        PowerPointParagraph item = deck.Slides[0].TextBoxes.Single().Paragraphs[0];
        Assert.Equal(OfficeColor.FromRgb(0, 0, 128), item.Runs[0].Color);
        Assert.Null(item.BulletSizePercent);
    }
}
