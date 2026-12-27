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

    [Fact]
    public void StyleConditionsOutsideTheSheetConditionsStay() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data");
        Fill(source, "styles.xml", "styles", """
            <style:style style:name="Struck" style:family="table-cell"><style:text-properties style:text-line-through-style="dotted"/></style:style>
            <style:style style:name="Alarm" style:family="table-cell" style:parent-style-name="Struck"><style:table-cell-properties fo:background-color="#FF0000"/><style:text-properties style:text-line-through-style="solid"/></style:style>
            """);
        Fill(source, "content.xml", "automatic-styles", """
            <style:style style:name="Mapped" style:family="table-cell"><style:map style:condition="cell-content()&gt;3" style:apply-style-name="Alarm" style:base-cell-address="Data.A1"/></style:style>
            """);
        Fill(source, "content.xml", "spreadsheet", """
            <table:table table:name="Data"><table:table-column/>
            <table:table-row><table:table-cell table:style-name="Mapped" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell></table:table-row>
            <table:table-row><table:table-cell table:style-name="Mapped" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell></table:table-row></table:table>
            """);
        XNamespace calc = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Single().Add(new XElement(calc + "conditional-formats",
            new XElement(calc + "conditional-format", new XAttribute(calc + "target-range-address", "Data.A1:Data.A1"),
                new XElement(calc + "condition", new XAttribute(calc + "apply-style-name", "Alarm"), new XAttribute(calc + "value", ">4"), new XAttribute(calc + "base-cell-address", "Data.A1")),
                // Nothing closes this one.
                new XElement(calc + "condition", new XAttribute(calc + "apply-style-name", "Alarm"), new XAttribute(calc + "value", "formula-is("), new XAttribute(calc + "base-cell-address", "Data.A1")))));
        source.Package.MarkXmlDirty("content.xml");

        using ExcelDocument workbook = source.ConvertToExcelWithEvidence().Value;
        byte[] saved = workbook.ToBytes();

        XElement[] rules = XElement.Parse(PartText(saved, "xl/worksheets/sheet1.xml")).Descendants().Where(element => element.Name.LocalName == "cfRule").ToArray();
        Assert.Equal("4", Assert.Single(rules, rule => ((string)rule.Parent!.Attribute("sqref")!).StartsWith("A1", StringComparison.Ordinal)).Value);
        Assert.Single(rules, rule => ((string)rule.Parent!.Attribute("sqref")!).StartsWith("A2", StringComparison.Ordinal));
        Assert.All(XElement.Parse(PartText(saved, "xl/styles.xml")).Descendants().Where(element => element.Name.LocalName == "dxf"),
            look => Assert.Contains(look.Descendants(), element => element.Name.LocalName == "strike"));
    }

    [Fact]
    public void StyleConditionsAreReportedOnlyWhereSheetConditionsDoNotReplaceThem() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data");
        Fill(source, "styles.xml", "styles", """
            <style:style style:name="Alarm" style:family="table-cell"><style:table-cell-properties fo:background-color="#FF0000"/></style:style>
            <style:style style:name="Turned" style:family="table-cell"><style:table-cell-properties style:rotation-angle="45"/></style:style>
            """);
        Fill(source, "content.xml", "automatic-styles", """
            <style:style style:name="Repeated" style:family="table-cell"><style:map style:condition="cell-content()&gt;3" style:apply-style-name="Alarm" style:base-cell-address="Data.A1"/></style:style>
            <style:style style:name="Kept" style:family="table-cell"><style:map style:condition="cell-content()&gt;2" style:apply-style-name="Alarm" style:base-cell-address="Data.B1"/></style:style>
            <style:style style:name="Lost" style:family="table-cell"><style:map style:condition="is-true-formula([.A1]&gt;2)" style:apply-style-name="Alarm" style:base-cell-address="Data.C1"/></style:style>
            """);
        Fill(source, "content.xml", "spreadsheet", """
            <table:table table:name="Data"><table:table-column/><table:table-row>
            <table:table-cell table:style-name="Repeated" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell>
            <table:table-cell table:style-name="Kept" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell>
            <table:table-cell table:style-name="Lost" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell></table:table-row>
            <calcext:conditional-formats>
            <calcext:conditional-format calcext:target-range-address="Data.A1:Data.A1"><calcext:condition calcext:apply-style-name="Alarm" calcext:value="&gt;3" calcext:base-cell-address="Data.A1"/></calcext:conditional-format>
            <calcext:conditional-format calcext:target-range-address="Data.B1:Data.B1"><calcext:color-scale/></calcext:conditional-format>
            <calcext:conditional-format calcext:target-range-address="Data.D1:Data.D1"><calcext:condition calcext:apply-style-name="Turned" calcext:value="&gt;3" calcext:base-cell-address="Data.D1"/></calcext:conditional-format>
            </calcext:conditional-formats></table:table>
            """);

        var result = source.ConvertToExcelWithEvidence();
        using ExcelDocument workbook = result.Value;

        Assert.Equal(new[] { "A1", "B1", "D1" }, workbook["Data"].GetConditionalFormattingRules().Select(rule => rule.Range).OrderBy(range => range, StringComparer.Ordinal));
        // The color scale, and the turned text that a condition cannot set.
        Assert.Equal(2, Assert.Single(result.Report.ForFeature("conditional-formatting"), mapping => mapping.Status == OdfConversionMappingStatus.Unsupported).Count);
        Assert.Contains(result.Report.ForFeature("source-conditional-style-maps"), mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Fact]
    public void FormattedErrorsStayErrorsAndLinesBeforeFormattedTextStay() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data");
        Fill(source, "content.xml", "automatic-styles", """<style:style style:name="Loud" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="Flat" style:family="table-cell"><style:table-cell-properties fo:wrap-option="no-wrap"/></style:style>""");
        Fill(source, "content.xml", "spreadsheet", """
            <table:table table:name="Data"><table:table-column/><table:table-row>
            <table:table-cell office:value-type="string" calcext:value-type="error"><text:p><text:span text:style-name="Loud">#DIV/0!</text:span></text:p></table:table-cell>
            <table:table-cell table:style-name="Flat" office:value-type="string"><text:p/><text:p><text:span text:style-name="Loud">X</text:span></text:p></table:table-cell>
            </table:table-row></table:table>
            """);

        using ExcelDocument workbook = source.ConvertToExcelWithEvidence().Value;
        byte[] saved = workbook.ToBytes();

        XElement[] cells = XElement.Parse(PartText(saved, "xl/worksheets/sheet1.xml")).Descendants().Where(element => element.Name.LocalName == "c").ToArray();
        Assert.Equal("e", (string?)cells[0].Attribute("t"));
        XElement format = XElement.Parse(PartText(saved, "xl/styles.xml")).Elements().Single(element => element.Name.LocalName == "cellXfs").Elements().ElementAt((int?)cells[1].Attribute("s") ?? 0);
        Assert.DoesNotContain(format.Descendants(), element => (string?)element.Attribute("wrapText") is "1" or "true");
        XElement[] texts = new[] { "xl/sharedStrings.xml", "xl/worksheets/sheet1.xml" }.SelectMany(part => XElement.Parse(PartText(saved, part)).Descendants()).ToArray();
        Assert.Contains(texts, element => element.Name.LocalName == "r" && element.Value.EndsWith("X", StringComparison.Ordinal) && element.Descendants().Any(child => child.Name.LocalName == "b"));
    }

    [Fact]
    public void TextBoxKeepsItsLeastWidthGrowthAndDashedLine() {
        OdtDocument source = Text("""
            <style:style style:name="Box" style:family="graphic"><style:graphic-properties draw:auto-grow-height="true" fo:border="1pt dashed #000000" style:wrap="none" style:vertical-pos="from-top" style:horizontal-pos="from-left" style:vertical-rel="paragraph" style:horizontal-rel="paragraph"/></style:style>
            """, """<text:p><draw:frame draw:style-name="Box" text:anchor-type="paragraph" svg:width="0pt" svg:height="72pt"><draw:text-box fo:min-width="144pt"><text:p>Box</text:p></draw:text-box></draw:frame>Beside</text:p>""");

        using WordDocument word = source.ConvertToWordWithEvidence().Value;
        XElement body = XElement.Parse(PartText(word.ToBytes(), "word/document.xml"));

        Assert.Equal((144 * 12700).ToString(System.Globalization.CultureInfo.InvariantCulture), (string?)body.Descendants().First(element => element.Name.LocalName == "extent").Attribute("cx"));
        Assert.Contains(body.Descendants(), element => element.Name.LocalName == "spAutoFit");
        Assert.Equal("dash", (string?)Assert.Single(body.Descendants(), element => element.Name.LocalName == "prstDash").Attribute("val"));
    }

    [Theory]
    [InlineData(3, true)]
    [InlineData(4, false)]
    public void OutlinesOfMergedCellsCountAgainstTheCellLimit(int maximum, bool limited) {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data");
        Fill(source, "content.xml", "automatic-styles", """<style:style style:name="Framed" style:family="table-cell"><style:table-cell-properties fo:border="1pt solid #FF0000"/></style:style>""");
        Fill(source, "content.xml", "spreadsheet", """
            <table:table table:name="Data"><table:table-column/><table:table-row>
            <table:table-cell table:style-name="Framed" table:number-columns-spanned="4" office:value-type="string"><text:p>Merged</text:p></table:table-cell><table:covered-table-cell table:number-columns-repeated="3"/>
            </table:table-row></table:table>
            """);

        var result = source.ConvertToExcelWithEvidence(new OdsExcelExportOptions { MaxCells = maximum });
        using ExcelDocument workbook = result.Value;

        Assert.Equal(limited, result.Report.ForFeature("expansion-limits").Any());
    }

    [Fact]
    public void ValuesOfLaterSheetsComeBeforeTheLookOfBlankCells() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("First");
        source.AddSheet("Second");
        Fill(source, "content.xml", "automatic-styles", """<style:style style:name="Painted" style:family="table-cell"><style:table-cell-properties fo:background-color="#FFFF00"/></style:style>""");
        Fill(source, "content.xml", "spreadsheet", """
            <table:table table:name="First"><table:table-column table:default-cell-style-name="Painted"/><table:table-column table:number-columns-repeated="2"/><table:table-row>
            <table:table-cell/><table:table-cell table:style-name="Painted"/><table:table-cell office:value-type="float" office:value="1"/>
            </table:table-row></table:table>
            <table:table table:name="Second"><table:table-column/><table:table-row><table:table-cell table:number-columns-repeated="7" office:value-type="float" office:value="2"/></table:table-row></table:table>
            """);

        var result = source.ConvertToExcelWithEvidence(new OdsExcelExportOptions { MaxCells = 8 });
        using ExcelDocument workbook = result.Value;

        Assert.Equal(new[] { 1, 7 }, workbook.Inspect().Worksheets.Select(sheet => sheet.Cells.Count));
        Assert.True(result.Report.ForFeature("expansion-limits").Any());
    }

    [Fact]
    public void HeadingsLinksAndTextOnFillsOfADarkPageKeepTheirOwnColors() {
        OdtDocument source = Text("""
            <style:style style:name="Box" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#FFFF00" style:wrap="none" style:vertical-pos="from-top" style:horizontal-pos="from-left" style:vertical-rel="paragraph" style:horizontal-rel="paragraph"/></style:style>
            """, """
            <text:h text:outline-level="1">Unstyled</text:h><text:h text:style-name="Own" text:outline-level="1">Styled</text:h>
            <text:p><draw:frame draw:style-name="Box" text:anchor-type="paragraph" svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="3cm"><draw:text-box><text:p>Boxed</text:p></draw:text-box></draw:frame>Beside <text:a xlink:href="https://example.org/">link</text:a></text:p>
            """);
        Fill(source, "styles.xml", "styles", """
            <style:style style:name="Own" style:family="paragraph"><style:text-properties fo:font-size="31pt"/></style:style>
            <style:style style:name="Green" style:family="text"><style:text-properties fo:color="#00AA00"/></style:style>
            <style:style style:name="Internet_20_link" style:family="text" style:parent-style-name="Green"/>
            """);
        Fill(source, "styles.xml", "automatic-styles", """<style:page-layout style:name="Night"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" fo:margin="2cm" draw:fill="solid" draw:fill-color="#000000" fo:background-color="#000000"/></style:page-layout>""");
        Fill(source, "styles.xml", "master-styles", """<style:master-page style:name="Standard" style:page-layout-name="Night"/>""");

        using WordDocument word = source.ConvertToWordWithEvidence().Value;
        byte[] saved = word.ToBytes();
        XElement body = XElement.Parse(PartText(saved, "word/document.xml"));

        Assert.Equal("auto", ColorOf("Boxed"));
        Assert.Null(ColorOf("Beside "));
        Assert.Equal("00AA00", ColorOf("link"));
        XElement[] styles = XElement.Parse(PartText(saved, "word/styles.xml")).Elements().Where(element => element.Name.LocalName == "style").ToArray();
        XElement shared = Assert.Single(styles, style => Value(style, "styleId") == "Heading1");
        Assert.DoesNotContain(shared.Descendants(), element => element.Name.LocalName is "sz" or "rFonts");

        string? ColorOf(string text) => body.Descendants().Where(element => element.Name.LocalName == "r" && element.Value == text).Descendants()
            .FirstOrDefault(element => element.Name.LocalName == "color") is { } color ? Value(color, "val") : null;
        static string? Value(XElement element, string name) => element.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == name)?.Value;
    }

    [Theory]
    [InlineData("Missing", true)]
    [InlineData("Body", false)]
    public void PresentationTableTemplatesReportStylesThatAreNotThere(string body, bool lost) {
        OdpDocument source = OdpDocument.Create();
        source.AddSlide("One");
        source.GetXml("content.xml").Descendants(OdfNamespaces.Draw + "page").Single().Remove();
        Fill(source, "styles.xml", "styles", $"""
            <style:default-style style:family="paragraph"><style:text-properties fo:color="#FF0000"/></style:default-style>
            <style:style style:name="Head" style:family="table-cell"><loext:graphic-properties draw:fill="solid" draw:fill-color="#003366"/></style:style>
            <style:style style:name="Body" style:family="table-cell"><loext:graphic-properties draw:fill="solid" draw:fill-color="#EEEEEE"/></style:style>
            <table:table-template table:name="plain"><table:first-row table:style-name="Head"/><table:body table:style-name="{body}"/></table:table-template>
            """);
        Fill(source, "content.xml", "automatic-styles", """<style:style style:name="Bold" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>""");
        // One element is the head and the row under it.
        Fill(source, "content.xml", "presentation", """
            <draw:page draw:name="One"><draw:frame svg:x="1cm" svg:y="1cm" svg:width="8cm" svg:height="3cm"><table:table table:template-name="plain" table:use-first-row-styles="true"><table:table-column/>
            <table:table-row table:number-rows-repeated="2"><table:table-cell><text:p><text:span text:style-name="Bold">Head</text:span></text:p></table:table-cell></table:table-row></table:table></draw:frame></draw:page>
            """);

        var result = source.ConvertToPowerPointWithEvidence();
        using PowerPointDocument deck = result.Value;

        Assert.Equal(lost, result.Report.ForFeature("table-appearance").Any(mapping => mapping.Status == OdfConversionMappingStatus.Unsupported));
        Assert.Equal(OfficeColor.Red, Assert.Single(deck.Slides[0].Tables).GetCell(0, 0).Paragraphs[0].Runs.Single().Color);
    }
}
