using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

/// <summary>Page setup and layout written the way Writer and Calc write it, up to the pages of the PDF.</summary>
public sealed class OpenDocumentPageLayoutTests {
    private static readonly XNamespace CalcExt = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";

    private const string TwoPageStyles = """
        <style:page-layout style:name="Upright"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait" fo:margin="2cm"/><style:header-style/></style:page-layout>
        <style:page-layout style:name="Wide"><style:page-layout-properties fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape" fo:margin="1cm"/><style:header-style/></style:page-layout>
        """;

    private const string TwoMasterPages = """
        <style:master-page style:name="Standard" style:page-layout-name="Upright"><style:header><text:p>Letter header</text:p></style:header></style:master-page>
        <style:master-page style:name="Appendix" style:page-layout-name="Wide"><style:header><text:p>Appendix header</text:p></style:header></style:master-page>
        """;

    [Fact]
    public void AParagraphThatNamesAnotherPageStyleStartsPagesOfThatStyle() {
        OdtDocument source = Text("""<style:style style:name="Start" style:family="paragraph" style:master-page-name="Appendix"/>""",
            """<text:p>First</text:p><text:numbered-paragraph><text:p text:style-name="Start">Second</text:p></text:numbered-paragraph>""");
        Fill(source, "styles.xml", "automatic-styles", TwoPageStyles);
        Fill(source, "styles.xml", "master-styles", TwoMasterPages);

        PdfDocument pdf = Export(source.ToPdf(null, out _));

        using WordDocument word = source.ConvertToWordWithEvidence().Value;
        Assert.Equal(new[] { "Letter header", "Appendix header" }, word.Sections.Select(section => section.PageSetup.Header.Paragraphs.First().Text));
        Assert.Equal(new[] { "First", "• Second" }, pdf.Pages.Select(page => Flat(page.ExtractText())));
        Assert.Equal(new[] { false, true }, pdf.Pages.Select(page => page.GetPageSize().Width > page.GetPageSize().Height));
    }

    [Fact]
    public void ATableThatStartsAPageAndAPictureInATextBoxKeepTheirPlace() {
        OdtDocument source = Text("""<style:style style:name="Break" style:family="table"><style:table-properties fo:break-before="page"/></style:style>""",
            """
            <text:p><draw:frame text:anchor-type="as-char" svg:width="6cm" svg:height="5cm"><draw:text-box><text:p><draw:frame text:anchor-type="as-char" svg:width="4cm" svg:height="3cm"><draw:image xlink:href="Pictures/a.png"/></draw:frame>Caption</text:p></draw:text-box></draw:frame></text:p>
            <table:table table:style-name="Break"><table:table-column/><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table>
            """);
        source.Package.AddOrReplaceEntry("Pictures/a.png", OfficePngWriter.Encode(new OfficeRasterImage(4, 3, OfficeColor.Red)), "image/png");

        PdfDocument pdf = Export(source.ToPdf(null, out _));

        Assert.Equal(new[] { "Caption", "Cell" }, pdf.Pages.Select(page => Flat(page.ExtractText())));
        Assert.Single(pdf.Images.Extract());
        using WordDocument withoutImages = source.ConvertToWordWithEvidence(new OdtWordExportOptions { IncludeImages = false }).Value;
        Assert.DoesNotContain("<w:br", PartText(withoutImages.ToBytes(), "word/document.xml"));
    }

    [Fact]
    public void ANestedListOfAContinuedListGoesOnCounting() {
        const string levels = """<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/><text:list-level-style-number text:level="2" style:num-format="A" style:num-suffix=")"/></text:list-style>""";
        const string inner = """<text:list text:style-name="L" text:continue-numbering="true"><text:list-item><text:list><text:list-item><text:p>{0}</text:p></text:list-item></text:list></text:list-item></text:list>""";
        OdtDocument source = Text(levels, """<text:list text:style-name="L"><text:list-item><text:p>one</text:p></text:list-item></text:list>""" +
            inner.Replace("{0}", "two") + inner.Replace("{0}", "three"));

        Assert.Equal("1. one A) two B) three", Flat(Export(source.ToPdf(null, out _)).ExtractText()));
    }

    [Fact]
    public void SheetsPrintOnTheirOwnPaperWithoutEmptyOrHiddenPages() {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Wide").Cell(0, 0).Text("Landscape");
        source.GetSheet("Wide")!.Cell(30, 0).Text("After the break");
        source.AddSheet("Upright").Cell(0, 0).Text("Portrait");
        source.AddSheet("Notes").Cell(0, 0).Text("Not printed");
        Fill(source, "styles.xml", "automatic-styles", TwoPageStyles);
        Fill(source, "styles.xml", "master-styles", TwoMasterPages);
        Fill(source, "content.xml", "automatic-styles", """
            <style:style style:name="T1" style:family="table" style:master-page-name="Appendix"><style:table-properties table:display="true"/></style:style>
            <style:style style:name="T2" style:family="table" style:master-page-name="Standard"><style:table-properties table:display="true"/></style:style>
            <style:style style:name="Break" style:family="table-row"><style:table-row-properties fo:break-before="page"/></style:style>
            """);
        XElement[] sheets = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").ToArray();
        sheets[0].SetAttributeValue(OdfNamespaces.Table + "style-name", "T1");
        sheets[0].Elements(OdfNamespaces.Table + "table-row").Last().SetAttributeValue(OdfNamespaces.Table + "style-name", "Break");
        sheets[1].SetAttributeValue(OdfNamespaces.Table + "style-name", "T2");
        sheets[2].SetAttributeValue(OdfNamespaces.Table + "style-name", "T2");
        sheets[2].SetAttributeValue(OdfNamespaces.Table + "print", "false");
        source.Package.MarkXmlDirty("content.xml");

        PdfDocument pdf = Export(source.ToPdf(null, out _));

        Assert.Equal(new[] { "Appendix header Landscape", "Appendix header After the break", "Letter header Portrait" },
            pdf.Pages.Select(page => Flat(page.ExtractText())));
        Assert.Equal(new[] { true, true, false }, pdf.Pages.Select(page => page.GetPageSize().Width > page.GetPageSize().Height));
    }

    [Fact]
    public void EditingAConvertedWorkbookKeepsNewValuesAndRenamedSheetsRight() {
        OdsDocument source = OdsDocument.Create();
        OdfStyle painted = source.Styles.CreateAutomatic(OdfStyleFamily.TableCell);
        painted.Element.Add(new XElement(OdfNamespaces.Style + "table-cell-properties", new XAttribute(OdfNamespaces.Fo + "background-color", "#FFFF00")));
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Text("Value");
        for (int row = 1; row < 100; row++) sheet.Cell(row, 0).StyleName = painted.Name;
        source.AddSheet("Notes").Cell(0, 0).Text("Not printed");
        source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Last().SetAttributeValue(OdfNamespaces.Table + "print", "false");
        source.Package.MarkXmlDirty("content.xml");
        using ExcelDocument workbook = source.ConvertToExcelWithEvidence().Value;

        Assert.Equal("Value", Flat(Export(workbook.ToPdf()).ExtractText()));
        workbook["Data"].CellValue(100, 1, "Added");
        workbook["Notes"].Name = "Private";

        Assert.Equal("Value Added", Flat(Export(workbook.ToPdf()).ExtractText()));
    }

    [Fact]
    public void RowBreaksOfParentStylesAndRepeatedRowsStartPages() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        for (int row = 0; row < 3; row++) sheet.Cell(row, 0).Text("Row");
        OdfStyle parent = source.Styles.CreateNamed("NewPage", OdfStyleFamily.TableRow);
        parent.Element.Add(new XElement(OdfNamespaces.Style + "table-row-properties", new XAttribute(OdfNamespaces.Fo + "break-before", "page")));
        OdfStyle child = source.Styles.CreateAutomatic(OdfStyleFamily.TableRow);
        child.ParentStyleName = parent.Name;
        XElement[] rows = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table-row").ToArray();
        XElement last = rows[rows.Length - 1];
        foreach (XElement row in rows.Skip(1)) if (row != last) row.Remove();
        last.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", "2");
        last.SetAttributeValue(OdfNamespaces.Table + "style-name", child.Name);
        source.Package.MarkXmlDirty("content.xml");

        Assert.Equal(new[] { "Row", "Row", "Row" }, Export(source.ToPdf(null, out _)).Pages.Select(page => Flat(page.ExtractText())));
    }

    [Fact]
    public void RepeatedColumnsBreakUpToTheirContentAndWithinTheLimitOfExcel() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        for (int column = 0; column < 3; column++) sheet.Cell(0, column).Text("Cell");
        Fill(source, "content.xml", "automatic-styles", """
            <style:style style:name="Co" style:family="table-column"><style:table-column-properties fo:break-before="page"/></style:style>
            <style:style style:name="Ro" style:family="table-row"><style:table-row-properties fo:break-before="page"/></style:style>
            """);
        XElement table = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Single();
        table.Elements(OdfNamespaces.Table + "table-column").Remove();
        table.AddFirst(new XElement(OdfNamespaces.Table + "table-column", new XAttribute(OdfNamespaces.Table + "style-name", "Co"),
            new XAttribute(OdfNamespaces.Table + "number-columns-repeated", "1000")));
        XElement row = table.Elements(OdfNamespaces.Table + "table-row").Single();
        row.SetAttributeValue(OdfNamespaces.Table + "style-name", "Ro");
        row.SetAttributeValue(OdfNamespaces.Table + "number-rows-repeated", "1027");
        table.Add(new XElement(row), new XElement(row));
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument workbook = result.Value;

        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "page-breaks" && mapping.Count == 1026 + 2);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "page-breaks-beyond-limit" && mapping.Count == 2 * 1027);
    }

    [Fact]
    public void PageStylesThatAlternateOverSeveralPagesAreReported() {
        OdtDocument source = Text(string.Empty, "<text:p>Text</text:p>");
        Fill(source, "styles.xml", "automatic-styles", TwoPageStyles);
        Fill(source, "styles.xml", "master-styles", """
            <style:master-page style:name="Standard" style:page-layout-name="Upright" style:next-style-name="Back"/>
            <style:master-page style:name="Back" style:page-layout-name="Upright"/>
            """);
        Assert.Equal(OdfConversionMappingStatus.Converted, PageLayout());
        source.GetXml("styles.xml").Descendants(OdfNamespaces.Style + "master-page").Last().SetAttributeValue(OdfNamespaces.Style + "next-style-name", "Standard");

        Assert.Equal(OdfConversionMappingStatus.Approximated, PageLayout());

        OdfConversionMappingStatus PageLayout() {
            OdfConversionResult<WordDocument> result = source.ConvertToWordWithEvidence();
            using WordDocument word = result.Value;
            return result.Report.Mappings.Single(mapping => mapping.Feature == "page-layout").Status;
        }
    }

    [Fact]
    public void ValuesThatExcelCannotHoldAreReportedAndHighUnusedRowsConvert() {
        OdsDocument source = OdsDocument.Create();
        OdsSheet sheet = source.AddSheet("Data");
        sheet.Cell(0, 0).Number(1);
        sheet.Cell(0, 1).Number(2);
        sheet.Cell(1, 0).Text("x");
        Fill(source, "content.xml", "automatic-styles", """<style:style style:name="High" style:family="table-row"><style:table-row-properties style:row-height="500pt"/></style:style>""");
        XElement table = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Single();
        XElement[] cells = table.Descendants(OdfNamespaces.Table + "table-cell").ToArray();
        cells[0].SetAttributeValue(OdfNamespaces.Office + "value", "1e400");
        cells[1].SetAttributeValue(OdfNamespaces.Office + "value", "10000000000000000000000000001");
        cells[2].ReplaceWith(new XElement(OdfNamespaces.Table + "table-cell", new XAttribute(OdfNamespaces.Office + "value-type", "string"),
            new XAttribute(OdfNamespaces.Office + "string-value", string.Empty), new XElement(OdfNamespaces.Text + "p", "Err:522")));
        table.Add(new XElement(OdfNamespaces.Table + "table-row", new XAttribute(OdfNamespaces.Table + "number-rows-repeated", "1048574"),
            new XElement(OdfNamespaces.Table + "table-cell", new XAttribute(OdfNamespaces.Table + "number-columns-repeated", "16384"))));
        foreach (XElement row in table.Elements(OdfNamespaces.Table + "table-row")) row.SetAttributeValue(OdfNamespaces.Table + "style-name", "High");
        source.Package.MarkXmlDirty("content.xml");

        OdfConversionResult<ExcelDocument> result = source.ConvertToExcelWithEvidence();
        using ExcelDocument workbook = result.Value;

        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "invalid-values" && mapping.Count == 1);
        Assert.Contains(result.Report.Mappings, mapping => mapping.Feature == "approximated-values" && mapping.Count == 2);
    }

    [Fact]
    public void ReplacementTextKeepsBlankCellsAtTheEndOfASheet() {
        using ExcelDocument workbook = ExcelDocument.Create();
        ExcelSheet sheet = workbook.AddSheet("Data");
        sheet.CellValue(1, 1, "Value");
        sheet.CellBold(3, 1, true);

        Assert.Equal("Value", Flat(Export(workbook.ToPdf()).ExtractText()));
        Assert.Equal("Value - -", Flat(Export(workbook.ToPdf(new ExcelPdfExportOptions { EmptyCellText = "-" })).ExtractText()));
    }

    [Fact]
    public void AnEmptyLineKeepsItsOwnSizeOverItsNamedStyle() {
        OdtDocument source = Text("""<style:style style:name="Small" style:family="paragraph" style:parent-style-name="Big"><style:text-properties fo:font-size="12pt"/></style:style>""",
            """<text:p text:style-name="Small"/><text:p>Text</text:p>""");
        source.Styles.CreateNamed("Big", OdfStyleFamily.Paragraph).FontSizeValue = OdfLength.Points(24);
        Fill(source, "styles.xml", "automatic-styles", string.Empty);
        XElement styles = source.GetXml("styles.xml").Root!.Element(OdfNamespaces.Office + "styles")!;
        styles.Elements(OdfNamespaces.Style + "default-style").Remove();
        styles.AddFirst(new XElement(OdfNamespaces.Style + "default-style", new XAttribute(OdfNamespaces.Style + "family", "paragraph"),
            new XElement(OdfNamespaces.Style + "text-properties", new XAttribute(OdfNamespaces.Fo + "font-size", "12pt"))));

        using WordDocument word = source.ConvertToWordWithEvidence().Value;

        Assert.Contains("<w:sz w:val=\"24\"", PartText(word.ToBytes(), "word/document.xml"));
    }

    [Fact]
    public void ATableStaysInsideThePageBorder() {
        OdtDocument source = Text("""<style:style style:name="Ta" style:family="table"><style:table-properties style:width="16cm" table:align="margins"/></style:style>""",
            """<table:table table:style-name="Ta"><table:table-column/><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table>""");
        Fill(source, "styles.xml", "automatic-styles", """
            <style:page-layout style:name="Framed"><style:page-layout-properties fo:page-width="20cm" fo:page-height="20cm" fo:margin="2cm" fo:border="1pt solid #000000" fo:padding="1cm"/></style:page-layout>
            """);
        Fill(source, "styles.xml", "master-styles", """<style:master-page style:name="Standard" style:page-layout-name="Framed"/>""");

        using WordDocument word = source.ConvertToWordWithEvidence().Value;

        string xml = PartText(word.ToBytes(), "word/document.xml");
        double width = XElement.Parse(xml).Descendants().Where(element => element.Name.LocalName == "gridCol").Sum(column => (double)column.Attributes().Single());
        Assert.InRange(width, 1D, (14D / 2.54D * 72D - 2D) * 20D + 1D);
    }

    [Theory]
    [InlineData("2.5cm", 70.87)]
    [InlineData("0.75in", 54)]
    public void AColumnKeepsItsWidthOnPaper(string width, double points) {
        OdsDocument source = OdsDocument.Create();
        source.AddSheet("Data").Cell(0, 0).Text("Value");
        Fill(source, "content.xml", "automatic-styles", $"""<style:style style:name="Co" style:family="table-column"><style:table-column-properties style:column-width="{width}"/></style:style>""");
        XElement sheet = source.GetXml("content.xml").Descendants(OdfNamespaces.Table + "table").Single();
        sheet.Elements(OdfNamespaces.Table + "table-column").Remove();
        sheet.AddFirst(new XElement(OdfNamespaces.Table + "table-column", new XAttribute(OdfNamespaces.Table + "style-name", "Co")));
        source.Package.MarkXmlDirty("content.xml");

        using ExcelDocument workbook = source.ConvertToExcelWithEvidence().Value;

        // Seven pixels a character at 96 dpi, the way Excel measures its default font.
        double actual = Assert.Single(workbook["Data"].GetColumnDefinitions()).Width!.Value.ToLength(workbook["Data"]).ToPoints();
        Assert.InRange(actual, points - 0.8D, points + 0.8D);
    }

    internal static OdtDocument Text(string styles, string body) {
        OdtDocument document = OdtDocument.Create();
        Fill(document, "content.xml", "automatic-styles", styles);
        Fill(document, "content.xml", "text", body);
        return document;
    }

    internal static void Fill(OdfDocument document, string part, string element, string content) {
        var names = new Dictionary<string, XNamespace> {
            ["office"] = OdfNamespaces.Office, ["style"] = OdfNamespaces.Style, ["text"] = OdfNamespaces.Text, ["table"] = OdfNamespaces.Table,
            ["draw"] = OdfNamespaces.Draw, ["fo"] = OdfNamespaces.Fo, ["svg"] = OdfNamespaces.Svg, ["xlink"] = OdfNamespaces.XLink,
            ["presentation"] = OdfNamespaces.Presentation, ["loext"] = OdfNamespaces.LoExt, ["calcext"] = CalcExt, ["number"] = OdfNamespaces.Number
        };
        XElement parsed = XElement.Parse("<x " + string.Join(" ", names.Select(name => $"xmlns:{name.Key}=\"{name.Value}\"")) + ">" + content + "</x>");
        XElement root = document.Package.GetXml(part).Root!;
        XElement target = root.Descendants(OdfNamespaces.Office + element).FirstOrDefault() ?? new XElement(OdfNamespaces.Office + element);
        if (target.Parent == null) root.Element(OdfNamespaces.Office + "body")!.AddBeforeSelf(target);
        if (element != "automatic-styles") target.RemoveNodes();
        target.Add(parsed.Elements());
        document.Package.MarkXmlDirty(part);
    }

    internal static string PartText(byte[] package, string part) {
        using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(package));
        using var reader = new StreamReader(archive.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }

    internal static PdfDocument Export(PdfDocument pdf) =>
        PdfDocument.Load(new MemoryStream(pdf.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));

    internal static string Flat(string text) => string.Join(" ", text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));
}
