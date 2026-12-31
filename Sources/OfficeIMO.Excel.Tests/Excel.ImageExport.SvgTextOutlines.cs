using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelSvgTextOutlinesTests {
    public static IEnumerable<object[]> Layouts() => LayoutCases.Keys.Select(name => new object[] { name });

    private static readonly Dictionary<string, Action<ExcelSheet>> LayoutCases = new() {
        ["wrapped"] = s => {
            s.RowHeight(2, OfficeLength.Points(60));
            s.Cell(2, 2).Value("Several words that need more than one line").WrapText();
        },
        ["rotated"] = s => {
            s.RowHeight(2, OfficeLength.Points(70));
            s.Cell(2, 2).Value("Turned").TextRotation(45);
            s.Cell(2, 3).Value("Upright").TextRotation(90);
            s.Cell(2, 4).Value("Stack").TextRotation(255);
        },
        ["shrunk"] = s => s.Cell(2, 2).Value("Shrunk to fit its narrow cell").ShrinkToFit(),
        ["clipped by neighbours"] = s => {
            s.Cell(2, 2).Value("Too long for this cell");
            s.Cell(2, 3).Value(12);
            s.Cell(3, 3).Value("Centered and far too long").HorizontalAlignment = ExcelHorizontalAlignment.Center;
            s.Cell(3, 2).Value("x");
            s.Cell(3, 4).Value("y");
        },
        ["spilling over empty neighbours"] = s => {
            s.Cell(2, 2).Value("Runs over the empty cells beside it");
            s.Cell(3, 4).Value("Right aligned runs to the left").HorizontalAlignment = ExcelHorizontalAlignment.Right;
        },
        ["rich"] = s => {
            s.RowHeight(2, OfficeLength.Points(30));
            s.Cell(2, 2).RichText(
                new ExcelRichTextRun("Bold ") { Bold = true, Color = OfficeColor.Parse("FF0000") },
                new ExcelRichTextRun("large ") { Italic = true, FontSize = OfficeLength.Points(18), Color = OfficeColor.Parse("0563C1") },
                new ExcelRichTextRun("and more text"));
        },
        ["accounting"] = s => {
            s.Cell(2, 2).Value(1234.5);
            s.Cell(3, 2).Value(-6.25);
            foreach (int row in new[] { 2, 3 })
                s.Cell(row, 2).NumberFormat("_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)");
        },
        ["right-to-left"] = s => {
            ExcelCell left = s.Cell(2, 3).Value("السلام عليكم"), right = s.Cell(3, 3).Value("مرحبا بالعالم");
            left.FontFamily = right.FontFamily = "Arabic Fixture";
            right.HorizontalAlignment = ExcelHorizontalAlignment.Right;
        },
        ["shape"] = s => s.AddShape(2, 2, new ExcelShapeOptions {
            Text = "Text of a shape", Width = OfficeLength.Pixels(150), Height = OfficeLength.Pixels(50), StrokeColor = OfficeColor.Navy
        }),
        ["comment"] = s => s.AddComment("B2", "Needs a second look before it goes out", "Reviewer")
    };

    [Theory]
    [MemberData(nameof(Layouts))]
    public void SheetTextDrawnAsOutlinesLooksLikeThePng(string layout) {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Report");
        for (int column = 1; column <= 5; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Characters(10));
        LayoutCases[layout](sheet);
        ExcelImageExportOptions options = Options();
        options.Content |= ExcelImageExportContent.CommentBodies;

        AssertLooksLikePng(sheet.Range("A1:H9").ToImage(options.WithFormat(OfficeImageExportFormat.Svg)),
            sheet.Range("A1:H9").ToImage(options.WithFormat(OfficeImageExportFormat.Png)));
    }

    [Fact]
    public void PageHeadersAndFootersDrawnAsOutlinesLookLikeThePng() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 6; row++) sheet.Cell(row, 1).Value("Body " + row);
        sheet.PageSetup.PrintTitles(firstRow: 1, lastRow: 1, firstColumn: null, lastColumn: null);
        sheet.PageSetup.Header.Left.Text = "Plain header";
        sheet.PageSetup.Header.Center.Text = "&B&I&UStyled &A";
        sheet.PageSetup.Footer.Right.Text = "Page &P";
        sheet.AddManualRowPageBreak(3, save: false);
        ExcelImageExportOptions options = Options();
        options.Scope = ExcelImageExportScope.Range;
        options.Range = "A1:J6";
        options.PageBreaks = ExcelImageExportPageBreaks.Manual;

        IReadOnlyList<OfficeImageExportResult> svg = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Svg));
        IReadOnlyList<OfficeImageExportResult> png = sheet.ToImages(options.WithFormat(OfficeImageExportFormat.Png));

        Assert.Equal(2, svg.Count);
        for (int page = 0; page < svg.Count; page++) AssertLooksLikePng(svg[page], png[page]);
        Assert.Contains("aria-label=\"Page 2\"", Encoding.UTF8.GetString(svg[1].Bytes), StringComparison.Ordinal);
        AssertEachShapeOnce(svg[1]);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellTextOfALargerPngStandsOnTheBaselineOfTheSvg(bool rich) {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Report");
        if (rich) sheet.Cell(1, 1).RichText(new ExcelRichTextRun("HH") { Italic = true }, new ExcelRichTextRun("HHH"));
        else sheet.Cell(1, 1).Value("HHHHH");
        ExcelImageExportOptions options = Options();
        options.Scale = 1D;
        options.SvgTextAsPaths = false;

        XElement svg = XElement.Parse(Encoding.UTF8.GetString(sheet.Range("A1:A1").ToImage(options.WithFormat(OfficeImageExportFormat.Svg)).Bytes));
        double baseline = svg.Descendants().Where(e => e.Name.LocalName == "text")
            .Select(e => double.Parse(e.Attribute("y")!.Value, System.Globalization.CultureInfo.InvariantCulture)).Distinct().Single();
        ExcelImageExportOptions large = options.WithFormat(OfficeImageExportFormat.Png);
        large.Scale = 3D;
        Assert.True(OfficeRasterImageDecoder.TryDecode(sheet.Range("A1:A1").ToImage(large).Bytes, out OfficeRasterImage? image));
        int foot = Enumerable.Range(0, image!.Height).Last(y => Enumerable.Range(0, image.Width).Count(x => image.GetPixel(x, y).R < 128) >= 15);

        Assert.InRange((foot + 1) / 3D - baseline, -0.25D, 0.25D);
    }

    [Fact]
    public void RepeatedLettersOfASheetAreDefinedOnce() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Report");
        for (int row = 1; row <= 20; row++) sheet.Cell(row, 1).Value("noon " + row);
        ExcelImageExportOptions options = Options().WithFormat(OfficeImageExportFormat.Svg);
        options.SvgResourceIdPrefix = "left-";

        // n, o and ten digits.
        string[] ids = AssertEachShapeOnce(sheet.Range("A1:B20").ToImage(options));
        Assert.Equal(12, ids.Length);
        Assert.All(ids, id => Assert.StartsWith("left-", id, StringComparison.Ordinal));
    }

    private static string[] AssertEachShapeOnce(OfficeImageExportResult result) {
        XElement svg = XElement.Parse(Encoding.UTF8.GetString(result.Bytes));
        string[] ids = svg.Descendants().Where(e => e.Name.LocalName == "path").Select(e => e.Attribute("id")?.Value).OfType<string>().ToArray();
        Assert.Equal(ids.Distinct(), ids);
        Assert.All(svg.Descendants().Where(e => e.Name.LocalName == "use"), use => Assert.Contains(use.Attribute("href")!.Value.Substring(1), ids));
        return ids;
    }

    [Fact]
    public void OutlinedCellsLeaveOutTheTextTheyHide() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(8));
        sheet.Cell(1, 1).Value("Visible prefix HIDDEN-SUFFIX");
        sheet.Cell(2, 1).RichText(new ExcelRichTextRun("Visible ") { Bold = true }, new ExcelRichTextRun("prefix HIDDEN-SUFFIX"));
        ExcelImageExportOptions options = Options().WithFormat(OfficeImageExportFormat.Svg);

        OfficeImageExportResult result = sheet.Range("A1:A2").ToImage(options);
        XElement svg = XElement.Parse(Encoding.UTF8.GetString(result.Bytes));

        string[] labels = svg.Descendants().Select(e => e.Attribute("aria-label")?.Value).OfType<string>().ToArray();
        Assert.Equal(2, labels.Length);
        Assert.All(labels, label => Assert.StartsWith("Vis", label, StringComparison.Ordinal));
        Assert.DoesNotContain(labels, label => label.IndexOf("HIDDEN", StringComparison.Ordinal) >= 0);
        Assert.Equal(2, result.Diagnostics.Count(d => d.Code == ExcelImageExportDiagnosticCodes.CellTextClipped));
        // Hidden letters are left out, so no shape starts far behind the cell.
        foreach (XElement path in svg.Descendants().Where(e => e.Name.LocalName == "path")) {
            double start = double.Parse(path.Attribute("d")!.Value.Split('M').Last().Split(' ')[0], System.Globalization.CultureInfo.InvariantCulture);
            Assert.True(start < result.Width + 40D, "A letter outside the cell was drawn.");
        }
    }

    [Fact]
    public void CellsWithoutARegisteredOutlineStayText() {
        using ExcelDocument document = ExcelDocument.Create(new MemoryStream());
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Value("Known");
        sheet.Cell(2, 1).Value("漢字");
        OfficeImageExportResult result = sheet.Range("A1:B2").ToImage(Options().WithFormat(OfficeImageExportFormat.Svg));
        XElement svg = XElement.Parse(Encoding.UTF8.GetString(result.Bytes));

        Assert.Equal("Known", Assert.Single(svg.Descendants(), e => e.Attribute("aria-label") != null).Attribute("aria-label")!.Value);
        Assert.Equal("漢字", string.Concat(svg.Descendants().Where(e => e.Name.LocalName == "text").Select(e => e.Value)));
    }

    private static ExcelImageExportOptions Options() {
        var options = new ExcelImageExportOptions {
            Scale = 2D, Gridlines = null, SvgTextAsPaths = true, TextShapingProvider = OfficeManagedTextShapingProvider.Instance
        };
        options.Fonts.AddRange(PortableVisualFontAssets.CreateSpreadsheetFonts());
        options.Fonts.Add("Arabic Fixture", File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "NotoSansArabic-Regular.ttf")));
        return options;
    }

    private static void AssertLooksLikePng(OfficeImageExportResult svg, OfficeImageExportResult png) {
        string markup = Encoding.UTF8.GetString(svg.Bytes);
        Assert.DoesNotContain("<text", markup, StringComparison.Ordinal);
        Assert.DoesNotContain("data:font", markup, StringComparison.Ordinal);
        Assert.True(OfficeSvgDrawingReader.TryRead(svg.Bytes, out OfficeDrawing? read));
        OfficeRasterImage actual = OfficeDrawingRasterRenderer.Render(read!,
            new OfficeDrawingRasterRenderOptions { Scale = svg.Width / read!.Width, Background = OfficeColor.White });
        Assert.True(OfficeRasterImageDecoder.TryDecode(png.Bytes, out OfficeRasterImage? expected));
        Assert.Equal((expected!.Width, expected.Height), (actual.Width, actual.Height));
        long ink = 0L, difference = 0L;
        for (int y = 0; y < expected.Height; y++) for (int x = 0; x < expected.Width; x++) {
            OfficeColor a = expected.GetPixel(x, y), b = actual.GetPixel(x, y);
            ink += 765 - a.R - a.G - a.B;
            difference += Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B);
        }
        Assert.True(ink > 0L);
        Assert.True(difference < ink * 0.03D, $"The outlines differ from the PNG by {(double)difference / ink:P1} of its ink.");
    }
}
