using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>
/// A cell anchor names cells, and hidden rows and columns take no space. Rows are 20 and columns 64 pixels here.
/// </summary>
public class ExcelDrawingsInHiddenCellsTests {
    private static readonly byte[] Png = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    [Theory]
    [InlineData("filtered")]
    [InlineData("collapsed")]
    public void DrawingsThatReachVisibleRowsMatchDrawingsThatStartThere(string hiddenBy) {
        using ExcelDocument fromHidden = CreateWorkbook(3, hiddenBy), fromVisible = CreateWorkbook(6, hiddenBy);
        ExcelRangeVisualInfo image = fromHidden.Sheets[0].CreateVisualSnapshot();

        // Rows 3 to 5 are hidden, so the drawings over rows 3 to 8 cover rows 6 to 8.
        ExcelVisualImage picture = Assert.Single(image.Images);
        AssertBox((64, 40, 128, 60), picture.X, picture.Y, picture.Width, picture.Height);
        ExcelVisualChart chart = Assert.Single(image.Charts);
        AssertBox((256, 40, 256, 60), chart.X, chart.Y, chart.Width, chart.Height);
        Assert.Equal(4, image.DrawingObjects.Count);
        Assert.All(image.DrawingObjects.Where(shape => shape.Text != "Turned"), shape => Assert.Equal((40D, 60D), (Math.Round(shape.Y), Math.Round(shape.Height))));
        ExcelVisualDrawingObject turned = image.DrawingObjects.Single(shape => shape.Text == "Turned");
        Assert.Equal((70D, 60D), (Math.Round(turned.Y + turned.Height / 2D), Math.Round(turned.Width)));
        Assert.DoesNotContain(image.Diagnostics, item => item.Code.EndsWith("anchor-hidden", StringComparison.Ordinal));

        Assert.Equal(fromVisible.Sheets[0].ToImage(Image()).Bytes, fromHidden.Sheets[0].ToImage(Image()).Bytes);
        Assert.Equal(PdfMarks(fromVisible), PdfMarks(fromHidden));
        // A print area that starts below the hidden rows holds them as well.
        fromVisible.Sheets[0].PageSetup.PrintArea = fromHidden.Sheets[0].PageSetup.PrintArea = "A6:N8";
        Assert.Equal(PdfMarks(fromVisible), PdfMarks(fromHidden));
        Assert.Contains("Boxed", string.Concat(PdfMarks(fromHidden).Select(mark => mark.Text)));
    }

    [Theory]
    [InlineData(ExcelDrawingPlacement.MoveAndSize, 40, 60)]
    [InlineData(ExcelDrawingPlacement.MoveOnly, 40, 120)]
    [InlineData(ExcelDrawingPlacement.FreeFloating, 40, 120)]
    public void PlacementDecidesWhetherAPictureKeepsItsSize(ExcelDrawingPlacement placement, double y, double height) {
        using ExcelDocument document = CreateGrid();
        ExcelSheet sheet = document.Sheets[0];
        sheet.AddImage("B3:C8", Png, new ExcelImageOptions { Placement = placement });
        HideRows(sheet, 3, 5);

        ExcelVisualImage picture = Assert.Single(sheet.CreateVisualSnapshot().Images);
        AssertBox((64, y, 128, height), picture.X, picture.Y, picture.Width, picture.Height);
        // Rows print 1.6 % higher than they are shown in this font, and a picture that sizes with them does as well.
        double printed = placement == ExcelDrawingPlacement.MoveAndSize ? 15.24D / 15D : 1D;
        Assert.Equal(height * 0.75D * printed, PdfPictureHeights(document).Single(), 1);
    }

    [Fact]
    public void DrawingsInHiddenCellsAloneStayOut() {
        using ExcelDocument document = CreateGrid();
        ExcelSheet sheet = document.Sheets[0];
        sheet.AddImage("B3:C5", Png, new ExcelImageOptions { Name = "Rows" });
        sheet.AddImage("G7:G8", Png, new ExcelImageOptions { Name = "Column" });
        // A picture with its own size reaches as far as it does with the rows shown: 60 pixels end in row 5, 61 in row 6.
        sheet.AddImage(3, 2, Png, new ExcelImageOptions { Name = "Inside", Width = OfficeLength.Pixels(20), Height = OfficeLength.Pixels(60) });
        sheet.AddImage(3, 4, Png, new ExcelImageOptions { Name = "Across", Width = OfficeLength.Pixels(20), Height = OfficeLength.Pixels(61) });
        // Only the first and last column are hidden here, so the picture covers the two between them.
        sheet.AddImage("G10:J11", Png, new ExcelImageOptions { Name = "Between" });
        sheet.GroupShapes(new ExcelDrawingObject[] {
            sheet.AddShape("D3:D4", new ExcelShapeOptions { Text = "Grouped" }), sheet.AddShape("E3:E4", new ExcelShapeOptions { Text = "Grouped" })
        });
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions {
            Row = 3, Column = 9, Width = OfficeLength.Pixels(200), Height = OfficeLength.Pixels(50), Title = "Hiddenchart"
        });
        HideRows(sheet, 3, 5);
        sheet.ColumnHidden(7, true);
        sheet.ColumnHidden(10, true);

        ExcelRangeVisualInfo image = sheet.CreateVisualSnapshot();
        Assert.Equal(new[] { "Across", "Between" }, image.Images.Select(item => item.Name));
        Assert.Equal((384D, 128D), (image.Images[1].X, image.Images[1].Width));
        Assert.Empty(image.Charts);
        Assert.Empty(image.DrawingObjects);
        Assert.Equal(new[] { "Column", "Inside", "Rows" }, image.Diagnostics.Where(item => item.Code == ExcelImageExportDiagnosticCodes.ImageAnchorHidden)
            .Select(item => item.Location!.Split('!')[1]).OrderBy(name => name, StringComparer.Ordinal));
        Assert.Contains(image.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.ChartAnchorHidden);
        Assert.Contains(image.Diagnostics, item => item.Code == ExcelImageExportDiagnosticCodes.DrawingShapeAnchorHidden);
        Assert.Equal(2, PdfPictureHeights(document).Length);
        Assert.DoesNotContain(PdfMarks(document), mark => mark.Text is "Hiddenchart" or "Grouped");

        // HTML lists the cells of hidden rows, and the drawings with them.
        Assert.Contains("Inside", document.ToHtml().ToString(), StringComparison.Ordinal);
    }

    [Fact]
    public void AHiddenPictureWithAnEndOutOfRangeDoesNotStopThePdf() {
        using ExcelDocument authored = CreateGrid();
        authored.Sheets[0].AddImage("A1:A1", Png);
        authored.Sheets[0].ColumnHidden(1, true);
        using ExcelDocument document = WithDrawingMarkup(authored, markup => Regex.Replace(markup, "(<\\w+:to>.*?rowOff>)-?\\d+", "${1}9223372036854775807"));

        Assert.Empty(PdfPictureHeights(document));
    }

    [Fact]
    public void RowsHiddenByDefaultCountAsHidden() {
        using ExcelDocument authored = ExcelDocument.Create();
        ExcelSheet sheet = authored.AddSheet("Data");
        foreach (int row in new[] { 1, 2, 6, 7, 8 }) {
            sheet.Cell(row, 1).Value("Row" + row);
            // Excel stores visible rows of such a sheet without a height too.
            if (row != 7) sheet.RowHeight(row, OfficeLength.Points(15));
        }
        sheet.DefaultRowHeight(OfficeLength.Points(15), hidden: true);
        sheet.AddImage("B3:C8", Png);
        // Row 20 and those after it are hidden up to an end far below the sheet.
        sheet.AddImage("B20:C21", Png);
        // Nothing of row 2 is left below the offset, and the picture ends in row 3.
        sheet.AddImage("E2:E3", Png, new ExcelImageOptions { OffsetY = OfficeLength.Pixels(20) });
        // Rows 3 to 5 lie between the visible ends of this one.
        sheet.AddImage("G2:G7", Png);
        using ExcelDocument document = WithDrawingMarkup(authored, markup => markup.Replace("row>21</", "row>900000000</"));

        Assert.Equal(new[] { (40D, 60D), (20D, 60D) }, document.Sheets[0].CreateVisualSnapshot().Images.Select(picture => (Math.Round(picture.Y), Math.Round(picture.Height))));
        // The PDF gives those rows no height either: the picture covers rows 6 to 8, which follow row 2.
        PdfMark[] marks = PdfMarks(document);
        PdfMark[] pictures = marks.Where(mark => mark.Text == "picture").ToArray();
        Assert.Equal(2, pictures.Length);
        Assert.All(pictures, mark => Assert.Equal(3D * 15.24D, mark.Height, 1));
        PdfMark drawn = pictures.OrderBy(mark => mark.X).First();
        Assert.Contains(marks, mark => mark.Text == "Row7");
        double Bottom(string text) => marks.Single(mark => mark.Text == text).Y;
        Assert.Equal(4D * 15.24D, Bottom("Row1") - Bottom("Row8"), 0);
        Assert.InRange(Bottom("Row8") - drawn.Y, 0D, 15D);
    }

    [Fact]
    public void GroupsLieTheSameOverRowsHiddenByDefaultAndByThemselves() {
        using ExcelDocument byDefault = CreateGroups(true), byThemselves = CreateGroups(false);
        (double, double, double, double)[] expected = Boxes(byThemselves);
        Assert.Equal(4, expected.Length);
        Assert.Equal(expected, Boxes(byDefault));

        static ExcelDocument CreateGroups(bool hiddenByDefault) {
            ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            foreach (int row in new[] { 1, 2, 6, 8, 9 }) {
                sheet.Cell(row, 1).Value("Row" + row);
                sheet.RowHeight(row, OfficeLength.Points(15));
            }
            // One group starts in a hidden row; the other only has one between its ends.
            foreach ((string upper, string lower) in new[] { ("B3:B6", "C8:C9"), ("E6:E6", "F8:F8") })
                sheet.GroupShapes(new ExcelDrawingObject[] {
                    sheet.AddShape(upper, new ExcelShapeOptions { Text = "Upper" }), sheet.AddShape(lower, new ExcelShapeOptions { Text = "Lower" })
                });
            if (!hiddenByDefault) foreach (int row in new[] { 3, 4, 5, 7 }) sheet.RowHidden(row, true);
            sheet.DefaultRowHeight(OfficeLength.Points(15), hidden: hiddenByDefault);
            return document;
        }

        static (double, double, double, double)[] Boxes(ExcelDocument document) => document.Sheets[0].Range("A1:G9").CreateVisualSnapshot().DrawingObjects
            .Select(item => (Math.Round(item.X), Math.Round(item.Y), Math.Round(item.Width), Math.Round(item.Height))).ToArray();
    }

    [Fact]
    public void DrawingFromHiddenRowsContinuesOverPageBreaksAndTheEdgeOfARange() {
        using ExcelDocument fromHidden = CreatePagedWorkbook(3), fromVisible = CreatePagedWorkbook(6);
        ExcelVisualImage below = Assert.Single(fromHidden.Sheets[0].Range("A8:D12").CreateVisualSnapshot().Images);
        AssertBox((64, -40, 128, 100), below.X, below.Y, below.Width, below.Height);

        PdfMark[] pages = PdfMarks(fromHidden);
        Assert.Equal(2, pages.Count(mark => mark.Text == "picture"));
        Assert.Equal(PdfMarks(fromVisible), pages);

        static ExcelDocument CreatePagedWorkbook(int startRow) {
            ExcelDocument document = CreateGrid();
            ExcelSheet sheet = document.Sheets[0];
            sheet.AddImage("B" + startRow + ":C10", Png);
            HideRows(sheet, 3, 5);
            sheet.AddManualRowPageBreak(7);
            return document;
        }
    }

    private static ExcelDocument CreateGrid() {
        ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        for (int row = 1; row <= 12; row++) {
            sheet.Cell(row, 1).Value(row == 1 ? "Head" : "Row" + row);
            sheet.Cell(row, 2).Value(row);
            sheet.RowHeight(row, OfficeLength.Points(15));
        }
        for (int column = 1; column <= 14; column++) sheet.ColumnWidth(column, ExcelColumnWidth.Length(OfficeLength.Pixels(64)));
        return document;
    }

    private static ExcelDocument CreateWorkbook(int startRow, string hiddenBy) {
        // An offset into a hidden row has no length left.
        OfficeLength inset = OfficeLength.Pixels(startRow == 3 ? 7 : 0);
        using ExcelDocument document = CreateGrid();
        ExcelSheet sheet = document.Sheets[0];
        sheet.AddImage("B" + startRow + ":C8", Png, new ExcelImageOptions { OffsetY = inset });
        sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B8", new ExcelChartOptions {
            Row = startRow, Column = 5, Width = OfficeLength.Pixels(256), Height = OfficeLength.Pixels(60), Title = "Chart"
        });
        sheet.AddShape("J" + startRow + ":J8", new ExcelShapeOptions { Text = "Boxed", OffsetY = inset });
        sheet.AddShape("K" + startRow + ":K8", new ExcelShapeOptions { Text = "Turned", Rotation = 90 });
        sheet.GroupShapes(new ExcelDrawingObject[] {
            sheet.AddShape("L" + startRow + ":L8", new ExcelShapeOptions { Text = "One" }), sheet.AddShape("M" + startRow + ":M8", new ExcelShapeOptions { Text = "Two" })
        });
        if (hiddenBy == "collapsed") {
            sheet.GroupRows(3, 5, collapsed: true);
        } else {
            sheet.Range("A1:B12").AutoFilter();
            HideRows(sheet, 3, 5);
        }
        // Excel anchors charts to two cells.
        return WithDrawingMarkup(document, markup => Regex.Replace(markup, "<(\\w+):oneCellAnchor>(.*?</\\w+:from>)<\\w+:ext [^>]*/>(.*?)</\\w+:oneCellAnchor>",
            "<$1:twoCellAnchor>$2<$1:to><$1:col>8</$1:col><$1:colOff>0</$1:colOff><$1:row>8</$1:row><$1:rowOff>0</$1:rowOff></$1:to>$3</$1:twoCellAnchor>"));
    }

    private const string Far = "9223372036854775807";

    [Theory]
    [InlineData("picture", "from", "col", "16384")]
    [InlineData("picture", "from", "row", "1048576")]
    [InlineData("picture", "from", "colOff", "-9223372036854775808")]
    [InlineData("picture", "from", "rowOff", "3000000000000")]
    [InlineData("picture", "to", "rowOff", Far)]
    [InlineData("shape", "from", "col", "abc")]
    [InlineData("shape", "from", "row", "-1")]
    [InlineData("shape", "from", "colOff", "-9223372036854775808")]
    [InlineData("group", "to", "colOff", Far)]
    [InlineData("chart", "from", "col", "16384")]
    [InlineData("chart", "from", "rowOff", Far)]
    [InlineData("wrapped chart", "from", "col", "16384")]
    [InlineData("picture", "from", "colOff", "9223372036854775808")]
    [InlineData("absolute", "pos", "x", "9223372036854775808")]
    [InlineData("chart", "ext", "cx", "3000000000000")]
    [InlineData("absolute", "pos", "y", "3000000000000")]
    [InlineData("absolute", "ext", "cy", Far)]
    public void ADrawingWithABrokenAnchorIsLeftOutAlone(string kind, string part, string field, string value) {
        using ExcelDocument source = CreateGrid();
        ExcelSheet sheet = source.Sheets[0];
        sheet.CellValue(1, 1, "Cell");
        if (kind is "picture" or "absolute") sheet.AddImage("B3:C5", Png, new ExcelImageOptions { Name = "Broken" });
        if (kind == "shape") sheet.AddShape("B3:C5", new ExcelShapeOptions { Text = "Broken", Rotation = 90 });
        if (kind == "group") sheet.GroupShapes(new ExcelDrawingObject[] {
            sheet.AddShape("B3:B5", new ExcelShapeOptions { Text = "Broken" }), sheet.AddShape("C3:C5", new ExcelShapeOptions { Text = "Broken" })
        });
        if (kind.EndsWith("chart", StringComparison.Ordinal)) sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions {
            Row = 3, Column = 2, Width = OfficeLength.Pixels(200), Height = OfficeLength.Pixels(80), Title = "Broken"
        });
        sheet.AddShape("E3:F5", new ExcelShapeOptions { Text = "Kept" });
        using ExcelDocument document = WithDrawingMarkup(source, markup => {
            if (kind == "absolute") {
                markup = new Regex("<xdr:twoCellAnchor[^>]*><xdr:from>.*?</xdr:to>", RegexOptions.Singleline)
                    .Replace(markup, "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"900000\" cy=\"900000\"/>", 1);
                markup = new Regex("</xdr:twoCellAnchor>").Replace(markup, "</xdr:absoluteAnchor>", 1);
            }
            if (kind == "wrapped chart") markup = WrapInChoice(markup, "graphicFrame");
            return part is "pos" or "ext"
                ? new Regex($"(<xdr:{part} [^>]*{field}=\")[^\"]*").Replace(markup, "${1}" + value, 1)
                : new Regex($"(<xdr:{part}>.*?<xdr:{field}>)[^<]*", RegexOptions.Singleline).Replace(markup, "${1}" + value, 1);
        });

        using OfficeIMO.Pdf.PdfDocument pdf = document.ToPdf(null, out OfficeConversionReport report);
        using PdfPigDocument pages = PdfPigDocument.Open(new MemoryStream(pdf.ToBytes()));
        string text = string.Concat(pages.GetPages().Select(page => page.Text));
        Assert.Contains("Cell", text);
        Assert.Contains("Kept", text);
        Assert.DoesNotContain("Broken", text);
        Assert.Empty(pages.GetPages().SelectMany(page => page.GetImages()));
        Assert.Contains(report.Diagnostics, item => item.Code == kind switch {
            "picture" or "absolute" => "worksheet-image", "chart" or "wrapped chart" => "worksheet-chart", _ => "worksheet-drawing-object"
        } && item.LossKind == OfficeConversionLossKind.Omission);

        foreach (OfficeImageExportFormat format in new[] { OfficeImageExportFormat.Png, OfficeImageExportFormat.Svg }) {
            OfficeImageExportResult image = document.Sheets[0].ToImage(new ExcelImageExportOptions { Format = format });
            Assert.Contains(image.Diagnostics, item => item.Code == (kind.EndsWith("chart", StringComparison.Ordinal)
                ? ExcelImageExportDiagnosticCodes.ChartSnapshotUnavailable : ExcelImageExportDiagnosticCodes.DrawingShapeUnsupported));
        }
        Assert.Contains("Cell", document.ToHtml().ToString(), StringComparison.Ordinal);
    }

    // Excel sizes a drawing from its cells, so an old size stored with it doesn't matter, also inside compatibility markup.
    [Fact]
    public void AWrappedShapeIsDrawnOverItsCellsWhateverSizeItStores() {
        using ExcelDocument source = CreateGrid();
        source.Sheets[0].AddShape("B3:C5", new ExcelShapeOptions { Text = "Kept" });
        using ExcelDocument document = WithDrawingMarkup(source, markup =>
            Regex.Replace(WrapInChoice(markup, "sp"), "(<a:ext cx=\")[^\"]*", "${1}3000000000000"));

        using OfficeIMO.Pdf.PdfDocument pdf = document.ToPdf(null, out OfficeConversionReport report);
        using PdfPigDocument pages = PdfPigDocument.Open(pdf.ToBytes());
        Assert.Contains("Kept", pages.GetPage(1).Text);
        Assert.DoesNotContain(report.Diagnostics, item => item.Code == "worksheet-drawing-object");
    }

    private static string WrapInChoice(string markup, string element) => new Regex($"<xdr:{element}[ >].*?</xdr:{element}>", RegexOptions.Singleline).Replace(markup,
        "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">$0</mc:Choice></mc:AlternateContent>", 1);

    [Theory]
    [InlineData("width:99999999999pt;height:20pt", "worksheet-header-footer-image")]
    [InlineData("width:20pt;height:1e300pt", "worksheet-header-footer-image")]
    [InlineData("width:3000pt;height:20pt", "header-image")]
    public void AHeaderPictureOfAnImpossibleSizeDoesNotStopTheExport(string size, string code) {
        using ExcelDocument source = CreateGrid();
        source.Sheets[0].SetHeaderImageCore(ExcelHeaderFooterPosition.Center, Png, "image/png", OfficeLength.Points(20), OfficeLength.Points(20));
        using var stream = new MemoryStream();
        source.Save(stream);
        ReplaceInPackage(stream, "\\.vml$", markup => Regex.Replace(markup, "width:[0-9.]+pt;height:[0-9.]+pt", size));
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(stream.ToArray()));

        using OfficeIMO.Pdf.PdfDocument pdf = document.ToPdf(null, out OfficeConversionReport report);
        Assert.NotEmpty(pdf.ToBytes());
        Assert.Contains(report.Diagnostics, item => item.Code == code);
        OfficeImageExportResult image = document.Sheets[0].ToImages(new ExcelImageExportOptions {
            Format = OfficeImageExportFormat.Png, Scope = ExcelImageExportScope.Range, Range = "A1:F6", PageBreaks = ExcelImageExportPageBreaks.Manual
        })[0];
        Assert.Equal(code != "header-image", image.Diagnostics.Any(item => item.Code == ExcelImageExportDiagnosticCodes.HeaderFooterUnsupported));
    }

    [Theory]
    [InlineData("&G Quarterly report", OfficeIMO.Pdf.PdfPageNumberStyle.Arabic)]
    [InlineData("Quarterly report &P of &N &G", OfficeIMO.Pdf.PdfPageNumberStyle.Arabic)]
    [InlineData("Quarterly report &P of &N &G", OfficeIMO.Pdf.PdfPageNumberStyle.UpperRoman)]
    public void AWideHeaderOrFooterPictureLeavesRoomForItsText(string text, OfficeIMO.Pdf.PdfPageNumberStyle numbers) {
        using ExcelDocument document = CreateGrid();
        ExcelSheet sheet = document.Sheets[0];
        sheet.SetHeaderImageCore(ExcelHeaderFooterPosition.Left, Png, "image/png", OfficeLength.Points(500), OfficeLength.Points(20));
        sheet.SetFooterImageCore(ExcelHeaderFooterPosition.Right, Png, "image/png", OfficeLength.Points(560), OfficeLength.Points(20));
        sheet.PageSetup.Header.Left.Text = text;
        sheet.PageSetup.Footer.Right.Text = text;

        using OfficeIMO.Pdf.PdfDocument pdf = document.ToPdf(new ExcelPdfExportOptions { PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions { PageNumberStyle = numbers } }, out OfficeConversionReport report);
        using PdfPigDocument pages = PdfPigDocument.Open(pdf.ToBytes());
        UglyToad.PdfPig.Content.Page page = pages.GetPage(1);
        var words = page.GetWords().Where(word => word.Text == "Quarterly" || word.Text == "report").Select(word => word.BoundingBox).ToArray();
        var images = page.GetImages().Select(image => image.BoundingBox).ToArray();
        Assert.Equal(4, words.Length);
        Assert.Equal(2, images.Length);
        Assert.All(images, image => Assert.InRange(image.Left, 0D, page.Width - image.Width));
        Assert.All(words, word => Assert.DoesNotContain(images, image =>
            word.Left < image.Right - 0.5D && word.Right > image.Left + 0.5D && word.Bottom < image.Top && word.Top > image.Bottom));
        Assert.Contains(report.Diagnostics, item => item.Code == "header-image");
    }

    [Fact]
    public void LongHeaderAndFooterTextWrapsBetweenTheMarginsLikeExcel() {
        string text = string.Join(" ", Enumerable.Range(1, 50).Select(number => $"w{number:000}"));
        var shortText = Lines("w001");
        var longText = Lines(text);

        // Excel keeps the first header line and the last footer line where a single line stands.
        Assert.Equal(shortText.Header[0].Y, longText.Header[0].Y, 1);
        Assert.Equal(shortText.Footer[0].Y, longText.Footer.Last().Y, 1);
        foreach (var lines in new[] { longText.Header, longText.Footer }) {
            Assert.Equal(3, lines.Length);
            Assert.Equal(text, string.Join(" ", lines.Select(line => line.Text)));
            Assert.All(lines, line => {
                Assert.InRange(line.Left, longText.Left - 1D, longText.Right);
                Assert.InRange(line.Right, longText.Left, longText.Right + 1D);
            });
        }

        // The lines beside a picture end at the margin too.
        var besidePicture = Lines(text, picture: true).Header;
        Assert.Equal(text, string.Join(" ", besidePicture.Select(line => line.Text)));
        Assert.All(besidePicture, line => {
            Assert.InRange(line.Left, longText.Left + 40D, longText.Right);
            Assert.InRange(line.Right, longText.Left, longText.Right + 1D);
        });

        static ((string Text, double Y, double Left, double Right)[] Header, (string Text, double Y, double Left, double Right)[] Footer, double Left, double Right) Lines(string text, bool picture = false) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 1).Value("Cell");
            const double sideMargin = 50.4D; // The 0.7 inch that a sheet without margins has.
            if (picture) sheet.SetHeaderImageCore(ExcelHeaderFooterPosition.Left, Png, "image/png", OfficeLength.Points(40), OfficeLength.Points(20));
            sheet.PageSetup.Header.Left.Text = (picture ? "&G" : string.Empty) + text;
            sheet.PageSetup.Footer.Center.Text = text;
            using var output = new MemoryStream();
            // Its own font, so that the lines and the report don't depend on the installed ones.
            var pdfOptions = new OfficeIMO.Pdf.PdfCreateOptions { ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic() };
            pdfOptions.RegisterNamedFontFamily(new OfficeIMO.Pdf.PdfEmbeddedFontFamily("Aptos", OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()));
            document.SaveAsPdf(output, new ExcelPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail, PdfOptions = pdfOptions });
            using PdfPigDocument pages = PdfPigDocument.Open(output.ToArray());
            UglyToad.PdfPig.Content.Page page = pages.GetPage(1);
            var lines = page.GetWords().Where(word => word.Text.StartsWith("w", StringComparison.Ordinal))
                .GroupBy(word => Math.Round(word.Letters[0].StartBaseLine.Y, 1)).OrderByDescending(line => line.Key)
                .Select(line => (string.Join(" ", line.OrderBy(word => word.BoundingBox.Left).Select(word => word.Text)), line.Key,
                    line.Min(word => word.BoundingBox.Left), line.Max(word => word.BoundingBox.Right))).ToArray();
            return (lines.Where(line => line.Key > page.Height / 2D).ToArray(), lines.Where(line => line.Key < page.Height / 2D).ToArray(), sideMargin, page.Width - sideMargin);
        }
    }

    private static ExcelDocument WithDrawingMarkup(ExcelDocument document, Func<string, string> change) {
        using var stream = new MemoryStream();
        document.Save(stream);
        ReplaceInPackage(stream, "drawings/drawing[0-9]*\\.xml$", change);
        return ExcelDocument.Load(new MemoryStream(stream.ToArray()));
    }

    private static void ReplaceInPackage(MemoryStream stream, string part, Func<string, string> change) {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
        ZipArchiveEntry entry = archive.Entries.Single(item => Regex.IsMatch(item.FullName, part));
        string markup;
        using (var reader = new StreamReader(entry.Open())) markup = reader.ReadToEnd();
        string changed = change(markup);
        Assert.NotEqual(markup, changed);
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(entry.FullName).Open());
        writer.Write(changed);
    }

    private static void HideRows(ExcelSheet sheet, int first, int last) {
        for (int row = first; row <= last; row++) sheet.RowHidden(row, true);
    }

    private static ExcelImageExportOptions Image() => new() { Format = OfficeImageExportFormat.Png };

    private static void AssertBox((double X, double Y, double Width, double Height) expected, double x, double y, double width, double height) =>
        Assert.Equal(expected, (Math.Round(x), Math.Round(y), Math.Round(width), Math.Round(height)));

    private static double[] PdfPictureHeights(ExcelDocument document) {
        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));
        return pdf.GetPages().SelectMany(page => page.GetImages()).Select(image => image.BoundingBox.Height).ToArray();
    }

    private readonly record struct PdfMark(int Page, string Text, double X, double Y, double Height);

    private static PdfMark[] PdfMarks(ExcelDocument document) {
        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));
        return pdf.GetPages().SelectMany(page =>
            page.GetWords().Select(word => (word.Text, word.BoundingBox)).Concat(page.GetImages().Select(image => (Text: "picture", image.BoundingBox)))
                .Select(mark => new PdfMark(page.Number, mark.Text, Math.Round(mark.BoundingBox.Left, 1), Math.Round(mark.BoundingBox.Bottom, 1), Math.Round(mark.BoundingBox.Height, 1))))
            .ToArray();
    }
}
