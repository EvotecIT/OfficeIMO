using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.Pdf;
using Xunit;
using static OfficeIMO.OpenDocument.Converters.Tests.OpenDocumentPageLayoutTests;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsTextFormatTests {
    [Theory]
    [InlineData("[$-415]d mmmm yyyy", "5 marca 2026", true)]
    [InlineData("[$-407]dddd, dd/mm/yy hh:mm;@", "Donnerstag, 05/03/26 12:30", true)]
    [InlineData("h:mm AM/PM", "12:30 PM", true)]
    [InlineData("[$-1000000]mm:ss.0", "30:00.0", true)]
    [InlineData("mmmmm", "2026-03-05", false)]
    public void DateFormatsKeepTheirPartsAndLanguageInOdsAndBack(string format, string shown, bool kept) {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value(new DateTime(2026, 3, 5, 12, 30, 0)).NumberFormat(format);

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        using ExcelDocument back = OdsDocument.Load(new MemoryStream(result.Value.ToBytes())).ToExcel();

        Assert.Equal(shown, back.Sheets[0].Cell(1, 1).GetFormattedText(CultureInfo.InvariantCulture));
        Assert.Equal(kept, result.Report.ForFeature("cell-format-details").Count == 0);
    }

    [Theory]
    [InlineData("h:mm AM/PM", ExcelDateSystem.NineteenHundred)]
    [InlineData("[$-409]h:mm\\ AM/PM;@", ExcelDateSystem.NineteenHundred)]
    [InlineData("h:mm AM/PM", ExcelDateSystem.NineteenFour)]
    [InlineData("h:mm", ExcelDateSystem.NineteenFour)]
    public void TimesOfDayKeepTheirValueInOdsAndBack(string format, ExcelDateSystem dateSystem) {
        using ExcelDocument source = ExcelDocument.Create();
        source.DateSystem = dateSystem;
        source.AddSheet("Data").Cell(1, 1).Value(0.75).NumberFormat(format);

        OdsDocument target = OdsDocument.Load(new MemoryStream(source.ToOds().ToBytes()));
        using ExcelDocument back = target.ToExcel();

        Assert.Equal(0.75, back.Sheets[0].Cell(1, 1).GetValue<double>(), 9);
    }

    [Theory]
    [InlineData(2U, 12.5, "12.50")]
    [InlineData(3U, 2000, "2,000")]
    [InlineData(10U, 0.125, "12.50%")]
    [InlineData(18U, 0.75, "6:00 PM")]
    [InlineData(20U, 0.75, "18:00")]
    [InlineData(22U, 46086.75, "3/5/2026 18:00")]
    [InlineData(46U, 1.5, "36:00:00")]
    public void BuiltInFormatsWithoutACodeInTheFileReachOds(uint id, double value, string shown) {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value(value).NumberFormat(ExcelBuiltInNumberFormats.GetCode(id)!);
        var package = new MemoryStream();
        byte[] saved = source.ToBytes();
        package.Write(saved, 0, saved.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            XElement styles = XElement.Parse(PartText(saved, "xl/styles.xml"));
            styles.Elements().Single(element => element.Name.LocalName == "numFmts").Remove();
            foreach (XAttribute format in styles.Descendants().Attributes("numFmtId").Where(static format => format.Value == "164")) format.Value = id.ToString(CultureInfo.InvariantCulture);
            archive.GetEntry("xl/styles.xml")!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/styles.xml").Open());
            writer.Write(styles.ToString(SaveOptions.DisableFormatting));
        }
        package.Position = 0;
        using ExcelDocument stored = ExcelDocument.Load(package);
        Assert.Equal(id, stored.Sheets[0].Cell(1, 1).GetStyle().NumberFormatId);

        OdsDocument target = OdsDocument.Load(new MemoryStream(stored.ToOds().ToBytes()));
        using ExcelDocument back = target.ToExcel();

        Assert.Equal(shown, back.Sheets[0].Cell(1, 1).GetFormattedText(CultureInfo.InvariantCulture));
        Assert.Equal(value, back.Sheets[0].Cell(1, 1).GetValue<double>(), 9);
        Assert.Equal(id is 18U or 20U or 46U, target.Sheets[0].Cell(0, 0).Value.Kind == OdsCellValueKind.Time);
    }

    [Fact]
    public void TextStoredInsideTheCellsReachesOdsDecodedAndWithItsSpaces() {
        (string Markup, string Text)[] cells = {
            ("<t>line_x000A_break</t>", "line\nbreak"),
            ("<t>_x005F_x000A_ literal</t>", "_x000A_ literal"),
            ("<t xml:space=\"preserve\">  both ends  </t>", "  both ends  "),
            ("<t/>", string.Empty),
            ("<t>" + new string('n', 32_800) + "</t>", new string('n', 32_800))
        };
        using ExcelDocument created = ExcelDocument.Create();
        created.AddSheet("Data");
        var package = new MemoryStream();
        created.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            archive.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" + string.Concat(cells.Select(static (cell, index) =>
                $"<row r=\"{index + 1}\"><c r=\"A{index + 1}\" t=\"inlineStr\"><is>{cell.Markup}</is></c></row>")) + "</sheetData></worksheet>");
        }

        package.Position = 0;
        using ExcelDocument source = ExcelDocument.Load(package);
        OdsDocument target = OdsDocument.Load(new MemoryStream(source.ConvertToOdsWithEvidence().Value.ToBytes()));

        Assert.Equal(cells.Select(static cell => cell.Text), Enumerable.Range(0, cells.Length).Select(row => target.Sheets[0].Cell(row, 0).Text));
    }

    [Fact]
    public void CellLanguageFileNamesAndTurnedShapesReachExcelAndPdf() {
        OdsDocument created = OdsDocument.Create();
        created.AddSheet("Data");
        Fill(created, "content.xml", "automatic-styles", """
            <number:date-style style:name="Names"><number:day/><number:text>. </number:text><number:month number:style="long" number:textual="true"/></number:date-style>
            <style:style style:name="Polish" style:family="table-cell" style:data-style-name="Names"><style:text-properties fo:language="pl" fo:country="PL"/></style:style>
            """);
        Fill(created, "styles.xml", "master-styles", """
            <style:master-page style:name="Default" style:page-layout-name="Layout"><style:header>
            <style:region-left><text:p><text:file-name text:display="name-and-extension">???</text:file-name></text:p></style:region-left>
            <style:region-right><text:p>(<text:file-name text:display="name">???</text:file-name>)</text:p></style:region-right>
            </style:header></style:master-page>
            """);
        Fill(created, "content.xml", "spreadsheet", """
            <table:table table:name="Data"><table:shapes><draw:custom-shape svg:width="4cm" svg:height="2cm" draw:transform="rotate (1.5707963267949) translate (3cm 9cm)"><text:p>Turned</text:p>
            <draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="rectangle" draw:enhanced-path="M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N"/></draw:custom-shape></table:shapes>
            <table:table-column/><table:table-row><table:table-cell table:style-name="Polish" office:value-type="date" office:date-value="2026-03-05"><text:p>5. marca</text:p></table:table-cell></table:table-row></table:table>
            """);
        string path = Path.Combine(Path.GetTempPath(), "ods-" + Guid.NewGuid().ToString("N") + ".ods");
        try {
            File.WriteAllBytes(path, created.ToBytes());
            OdsDocument source = OdsDocument.Load(path);
            using ExcelDocument workbook = source.ToExcel();

            Assert.Null(workbook.FilePath);
            Assert.Equal("&F", workbook.Sheets[0].PageSetup.Header.Left.Text);
            Assert.Equal("5. marca", workbook.Sheets[0].Cell(1, 1).GetFormattedText(CultureInfo.InvariantCulture));
            ExcelShape shape = Assert.Single(workbook.Sheets[0].Shapes);
            Assert.Equal(270D, (shape.Rotation + 360D) % 360D, 1);
            Assert.Equal(OfficeLength.Centimeters(4).ToPoints(), shape.Width.ToPoints(), 0);

            string text = Flat(Export(source.ToPdf()).ExtractText());
            Assert.Contains(Path.GetFileName(path), text);
            Assert.Contains("(" + Path.GetFileNameWithoutExtension(path) + ")", text);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ShapesTurnedAQuarterStayWhereTheyAreSeen(bool inCell) {
        OdsDocument created = OdsDocument.Create();
        created.AddSheet("Data");
        // The frame of 120 by 60 points is seen as 60 by 120 points, starting at 15 and 15 points.
        const string shape = """
            <draw:custom-shape svg:width="120pt" svg:height="60pt" draw:transform="rotate (1.5707963267949) translate (15pt 135pt)"><text:p>Turned</text:p>
            <draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="rectangle" draw:enhanced-path="M 0 0 L 21600 0 21600 21600 0 21600 0 0 Z N"/></draw:custom-shape>
            """;
        Fill(created, "content.xml", "spreadsheet", "<table:table table:name=\"Data\">" + (inCell ? string.Empty : "<table:shapes>" + shape + "</table:shapes>") +
            "<table:table-column/><table:table-row><table:table-cell>" + (inCell ? shape : string.Empty) + "</table:table-cell></table:table-row></table:table>");

        using ExcelDocument workbook = OdsDocument.Load(new MemoryStream(created.ToBytes())).ToExcel();
        using var file = new MemoryStream();
        workbook.Save(file);
        using var archive = new ZipArchive(file, ZipArchiveMode.Read);
        using Stream part = archive.Entries.Single(static item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal)).Open();
        XElement anchor = XDocument.Load(part).Root!.Elements().Single();
        XNamespace drawing = anchor.Name.Namespace;
        XElement start = anchor.Element(drawing + (inCell ? "from" : "pos"))!;
        double x = inCell ? (double)start.Element(drawing + "colOff")! : (double)start.Attribute("x")!;
        double y = inCell ? (double)start.Element(drawing + "rowOff")! : (double)start.Attribute("y")!;
        Assert.Equal(15D, x / 12700D, 1);
        Assert.Equal(15D, y / 12700D, 1);
        Assert.Equal(60D, (double)anchor.Element(drawing + "ext")!.Attribute("cx")! / 12700D, 1);
    }

    [Fact]
    public void FormatWordsStayVisibleAndTheStoredValueStaysTheSame() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Alpha").NumberFormat("\"Ref \"@");
        sheet.Cell(2, 1).Value(5).NumberFormat("\"Paid \"0\" pcs\"");
        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));

        OdsCell text = reopened.Sheets[0].Cell(0, 0);
        Assert.Equal("Ref Alpha", text.Text);
        Assert.Equal("Alpha", text.Value.LexicalValue);
        Assert.Equal("\"Paid \"0\" pcs\"", reopened.DataStyles.Single().ToExcelNumberFormatCode());
    }

    [Fact]
    public void ShapesHeadersAndFootersKeepTheirTextInBothDirections() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Plain").Cell(1, 1).Value("One");
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.Cell(1, 1).Value("Two");
        sheet.AddShape(4, 2, new ExcelShapeOptions {
            TextBox = true, Name = "Note", Text = "First\nSecond", OffsetX = OfficeLength.Pixels(6),
            Width = OfficeLength.Points(90), Height = OfficeLength.Points(30)
        });
        sheet.AddShape(OfficeLength.Points(75), OfficeLength.Points(150), new ExcelShapeOptions { TextBox = true, Text = "\nPlaced\n\nBelow\n", Fill = OfficeColor.Navy, StrokeColor = OfficeColor.Red, StrokeWidth = OfficeLength.Points(3),
            TextAlignment = OfficeAlignment.Justify });
        ExcelSheetPageSetup setup = sheet.PageSetup;
        setup.Header.Left.Text = "&\"Arial,Bold\"R&&D &A";
        setup.Footer.Center.Text = "Page &[Page] of &N\nPrinted &D &T";
        setup.Footer.Right.Text = "&Z&F&[Picture] &P+2 &P-1 &P+";
        setup.DifferentFirstPage = true;
        setup.FirstPageFooter.Center.Text = "Cover";

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.Contains(reopened.Styles.Automatic, style => style.Family == OdfStyleFamily.Graphic && style.Element.ToString().Contains("fill-color=\"#000080\"") &&
            style.Element.ToString().Contains("stroke-width=\"3pt\""));
        Assert.Contains(reopened.Styles.Automatic, style => style.TextAlign == "justify");
        Assert.Contains(reopened.Sheets[1].Element.Descendants(OdfNamespaces.Table + "shapes"), shapes => shapes.Descendants(OdfNamespaces.Text + "p").Count() == 5);
        using ExcelDocument back = reopened.ToExcel();

        Assert.Equal("Two", reopened.Sheets[1].Cell(0, 0).Text);
        Assert.Empty(back.Sheets[0].PageSetup.Footer.Center.Text);
        ExcelSheet target = back.Sheets[1];
        Assert.Equal(new[] { "First\nSecond", "\nPlaced\n\nBelow\n" }, target.Shapes.Select(shape => shape.Text.Replace("\r\n", "\n")).OrderBy(text => text.Length));
        ExcelShape note = target.Shapes.Single(shape => shape.Name == "Note");
        Assert.Contains(target.GetPlacedShapeTexts(), item => (item.Shape.Name, item.Shape.Row, item.Shape.Column, item.Shape.OffsetXPixels) == ("Note", 4, 2, 6));
        Assert.Equal(90D, note.Width.ToPoints(), 1);
        ExcelSheetPageSetup copied = target.PageSetup;
        Assert.Equal("R&&D &A", copied.Header.Left.Text);
        Assert.Equal("Page &P of &N\nPrinted &D &T", copied.Footer.Center.Text);
        Assert.Equal("&Z&F &P+2 &P-1 &P+", copied.Footer.Right.Text);
        Assert.True(copied.DifferentFirstPage);
        Assert.Equal("Cover", copied.FirstPageFooter.Center.Text);
        OdfConversionMapping omitted = Assert.Single(result.Report.Mappings, mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Equal(("headers-footers", 1), (omitted.Feature, omitted.Count));
    }

    [Fact]
    public void ShapesThatExcelImagesCannotDrawKeepTheirFormAndColors() {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Data");
        sheet.AddShape(2, 2, new ExcelShapeOptions {
            Text = "Freeform", Fill = OfficeColor.FromRgba(255, 0, 0, 51), StrokeColor = OfficeColor.FromRgba(0, 0, 255, 102)
        });
        sheet.AddShape(8, 2, new ExcelShapeOptions { ShapeType = OfficePresetShapeType.Ellipse, Text = "Round", StrokeColor = OfficeColor.Green });
        sheet.AddShape(14, 2, new ExcelShapeOptions { TextBox = true, TextRuns = new[] { new ExcelRichTextRun("White") { Color = OfficeColor.White } } });

        sheet.AddShape(20, 2, new ExcelShapeOptions { Text = "Paragraph", Fill = OfficeColor.Black });
        sheet.AddShape(26, 2, new ExcelShapeOptions { Text = "List", Fill = OfficeColor.Black });

        using ExcelDocument loaded = ExcelDocument.Load(EditDrawing(source, shapes => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            shapes[0].Descendants(a + "prstGeom").Single().ReplaceWith(new XElement(a + "custGeom", new XElement(a + "pathLst")));
            shapes[1].Descendants(a + "ln").Single().Element(a + "solidFill")!.ReplaceWith(new XElement(a + "gradFill"));
            foreach (XElement shape in shapes.Skip(3)) shape.Descendants(a + "rPr").Remove();
            XElement Defaults(string color) => new(a + "defRPr", new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", color))));
            XElement paragraph = shapes[3].Descendants(a + "p").Single();
            paragraph.Elements(a + "pPr").Remove();
            paragraph.AddFirst(new XElement(a + "pPr", Defaults("FFFF00")));
            XElement body = shapes[4].Descendants(a + "bodyPr").Single();
            body.Parent!.Elements(a + "lstStyle").Remove();
            body.AddAfterSelf(new XElement(a + "lstStyle", new XElement(a + "lvl1pPr", Defaults("00FFFF"))));
        }));
        OdsDocument target = loaded.ToOds();
        string style = Assert.Single(target.Styles.Automatic, item => item.Family == OdfStyleFamily.Graphic && item.Element.ToString().Contains("20%")).Element.ToString();
        Assert.Contains("fill-color=\"#FF0000\"", style, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("stroke-opacity=\"40%\"", style);
        Assert.Equal("Round", Assert.Single(target.Sheets[0].Element.Descendants(OdfNamespaces.Draw + "ellipse")).Value);
        Assert.Contains(target.Styles.Automatic, item => item.Family == OdfStyleFamily.Paragraph && item.Color == OfficeColor.White);
        Assert.Contains(target.Styles.Automatic, item => item.Family == OdfStyleFamily.Paragraph && item.Color == OfficeColor.FromRgb(255, 255, 0));
        Assert.Contains(target.Styles.Automatic, item => item.Family == OdfStyleFamily.Paragraph && item.Color == OfficeColor.FromRgb(0, 255, 255));
    }

    private static MemoryStream EditDrawing(ExcelDocument source, Action<XElement[]> edit) {
        var package = new MemoryStream();
        byte[] bytes = source.ToBytes();
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
            XDocument drawing;
            using (Stream content = entry.Open()) drawing = XDocument.Load(content);
            edit(drawing.Descendants().Where(element => element.Name.LocalName == "sp").ToArray());
            string name = entry.FullName;
            entry.Delete();
            using Stream target = archive.CreateEntry(name).Open();
            drawing.Save(target);
        }
        package.Position = 0;
        return package;
    }
}
