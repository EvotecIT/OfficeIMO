using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class ExcelOdsTextFormatTests {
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
        sheet.AddShape(OfficeLength.Points(75), OfficeLength.Points(150), new ExcelShapeOptions { TextBox = true, Text = "Placed\n\nBelow", Fill = OfficeColor.Navy, StrokeColor = OfficeColor.Red, StrokeWidth = OfficeLength.Points(3),
            TextAlignment = OfficeAlignment.Justify });
        ExcelSheetPageSetup setup = sheet.PageSetup;
        setup.Header.Left.Text = "&\"Arial,Bold\"R&&D &A";
        setup.Footer.Center.Text = "Page &[Page] of &N\nPrinted &D &T";
        setup.Footer.Right.Text = "&Z&F&[Picture]";
        setup.DifferentFirstPage = true;
        setup.FirstPageFooter.Center.Text = "Cover";

        OdfConversionResult<OdsDocument> result = source.ConvertToOdsWithEvidence();
        OdsDocument reopened = OdsDocument.Load(new MemoryStream(result.Value.ToBytes()));
        Assert.Contains(reopened.Styles.Automatic, style => style.Family == OdfStyleFamily.Graphic && style.Element.ToString().Contains("fill-color=\"#000080\"") &&
            style.Element.ToString().Contains("stroke-width=\"3pt\""));
        Assert.Contains(reopened.Styles.Automatic, style => style.TextAlign == "justify");
        Assert.Contains(reopened.Sheets[1].Element.Descendants(OdfNamespaces.Table + "shapes"), shapes => shapes.Descendants(OdfNamespaces.Text + "p").Count() == 3);
        using ExcelDocument back = reopened.ToExcel();

        Assert.Equal("Two", reopened.Sheets[1].Cell(0, 0).Text);
        Assert.Empty(back.Sheets[0].PageSetup.Footer.Center.Text);
        ExcelSheet target = back.Sheets[1];
        Assert.Equal(new[] { "First\nSecond", "Placed\n\nBelow" }, target.Shapes.Select(shape => shape.Text.Replace("\r\n", "\n")).OrderBy(text => text));
        ExcelShape note = target.Shapes.Single(shape => shape.Name == "Note");
        Assert.Contains(target.GetPlacedShapeTexts(), item => (item.Shape.Name, item.Shape.Row, item.Shape.Column, item.Shape.OffsetXPixels) == ("Note", 4, 2, 6));
        Assert.Equal(90D, note.Width.ToPoints(), 1);
        ExcelSheetPageSetup copied = target.PageSetup;
        Assert.Equal("R&&D &A", copied.Header.Left.Text);
        Assert.Equal("Page &P of &N\nPrinted &D &T", copied.Footer.Center.Text);
        Assert.Equal("&Z&F", copied.Footer.Right.Text);
        Assert.True(copied.DifferentFirstPage);
        Assert.Equal("Cover", copied.FirstPageFooter.Center.Text);
        OdfConversionMapping omitted = Assert.Single(result.Report.Mappings, mapping => mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Equal(("headers-footers", 1), (omitted.Feature, omitted.Count));
    }

    [Fact]
    public void AShapeWithItsOwnGeometryKeepsItsTranslucentColors() {
        using ExcelDocument source = ExcelDocument.Create();
        source.AddSheet("Data").AddShape(2, 2, new ExcelShapeOptions {
            Text = "Freeform", Fill = OfficeColor.FromRgba(255, 0, 0, 51), StrokeColor = OfficeColor.FromRgba(0, 0, 255, 102)
        });
        var package = new MemoryStream();
        byte[] bytes = source.ToBytes();
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName.StartsWith("xl/drawings/drawing", StringComparison.Ordinal));
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string changed = Regex.Replace(xml, "<((?:\\w+:)?)prstGeom([^>]*?) prst=\"\\w+\"([^>]*)>.*?</\\1prstGeom>", "<$1custGeom$2$3><$1pathLst/></$1custGeom>", RegexOptions.Singleline);
            Assert.NotEqual(xml, changed);
            string name = entry.FullName;
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open());
            writer.Write(changed);
        }
        package.Position = 0;

        using ExcelDocument loaded = ExcelDocument.Load(package);
        string style = Assert.Single(loaded.ToOds().Styles.Automatic, item => item.Family == OdfStyleFamily.Graphic).Element.ToString();
        Assert.Contains("fill-color=\"#FF0000\"", style, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(":opacity=\"20%\"", style);
        Assert.Contains("stroke-opacity=\"40%\"", style);
    }
}
