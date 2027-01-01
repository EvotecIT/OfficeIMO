using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using X = DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Columns and rows without a size of their own, in images and PDF files and under the drawings on them.</summary>
public sealed class ExcelDefaultCellSizeTests {
    // Row heights in points that Excel for Windows 16.0.20625 gives one line of text at 150 % display scaling, where rows are
    // multiples of half a point. The default height of the sheet is 14.5 points, which smaller text keeps.
    // Font size            8     9    10    11    12    14    16    18    20    24    28    36    48    72
    // Calibri           14.5  14.5  14.5  14.5  15.5  18.5    21  23.5    26    31    36    46  61.5    92
    // Aptos Narrow      14.5  14.5  14.5  14.5    16  18.5    21  23.5    26    31    37  47.5  62.5  93.5
    // Aptos             14.5  14.5  14.5  14.5    16  18.5    21  23.5    26    31    37  47.5  62.5  93.5
    // Arial             14.5  14.5  14.5  14.5  15.5  17.5    20  22.5    25  29.5    35  44.5    60  90.5
    // Times New Roman   14.5  14.5  14.5  14.5  15.5    18  20.5    23  25.5  30.5  35.5    46    61    92
    // Segoe UI          14.5    15    16  16.5  17.5    21    25    26    29    35  39.5    51    68   101
    // Verdana           14.5  14.5  14.5  14.5  15.5  17.5  19.5    23  24.5  30.5    34  43.5  58.5  87.5
    // Tahoma            14.5  14.5  14.5  14.5  15.5  17.5    20    22  24.5  29.5  34.5    44  58.5  87.5
    // Cambria           14.5  14.5  14.5  14.5  15.5  17.5    20  22.5    25    30  34.5  44.5    59  88.5
    // Courier New       14.5  14.5  14.5  14.5    16  18.5    21  23.5    26    31    36  46.5  61.5    92
    // Consolas          14.5  14.5  14.5  14.5  15.5    18  20.5    23  25.5  30.5  35.5  45.5  60.5  90.5
    // Georgia           14.5  14.5  14.5  14.5  15.5  17.5    20  22.5    25    30    35  44.5    59  88.5
    // As the workbook font it gives a row with text these points, and a column without a width these points:
    // Aptos 12: 16 and 60; AptosNarrow 12: 16 and 52; Arial 10: 12.5 and 48; Arial 12: 15.5 and 60;
    // Calibri 12: 15.5 and 52; Calibri 14: 18.5 and 64; Calibri 16: 21 and 72; Calibri 18: 23.5 and 80;
    // Cambria 11: 14 and 52; Consolas 11: 14.5 and 52; CourierNew 10: 13 and 52; Georgia 11: 14.5 and 64;
    // SegoeUI 10: 16 and 48; Tahoma 10: 12.5 and 48; TimesNewRoman 10: 13 and 44; TimesNewRoman 12: 15.5 and 52;
    // Verdana 10: 13.5 and 60.

    // Excel shows these columns 64 pixels wide.
    [Theory]
    [InlineData("Calibri", 11, 15)]
    [InlineData("Aptos Narrow", 11, 14.5)]
    [InlineData("Arial", 10, 12.75)]
    public void ColumnsAndRowsFollowTheFontAndTheSheet(string font, double size, double rowHeight) {
        using ExcelDocument document = Workbook(font, size, rowHeight);

        ExcelRangeVisualInfo image = document.Sheets[0].Range("A1:C3").CreateVisualSnapshot(new ExcelImageExportOptions());

        Assert.All(image.Columns, column => Assert.Equal(64D, column.Width));
        Assert.All(image.Rows, row => Assert.Equal(rowHeight * 96D / 72D, row.Height, 6));
    }

    [Theory]
    [InlineData("Aptos", 11)]
    [InlineData("Arial", 20)]
    public void ADrawingFarToTheRightStaysOnItsCell(string font, double size) {
        using ExcelDocument document = Workbook(font, size, 22.5);
        ExcelSheet sheet = document.Sheets[0];
        ExcelShape first = sheet.AddShape("A1:B2", new ExcelShapeOptions { Name = "First" });
        ExcelShape last = sheet.AddShape("Z30:AA31", new ExcelShapeOptions { Name = "Last" });
        sheet.GroupShapes(new ExcelDrawingObject[] { first, last }, "Both");

        ExcelRangeVisualInfo image = sheet.Range("A1:AB35").CreateVisualSnapshot(new ExcelImageExportOptions());

        ExcelVisualDrawingObject shape = image.DrawingObjects.Single(item => item.Name == "Last");
        Assert.Equal(image.Columns.Single(column => column.Index == 26).X, shape.X, 0);
        Assert.InRange(shape.Y - image.Rows.Single(row => row.Index == 30).Y, -1D, 1D);
    }

    // Excel for Mac stores a base width of ten characters: 80 pixels with digits of seven, the width used for a missing font.
    // A width stored for the column comes first, also when Excel did not mark it as set by hand.
    [Theory]
    [InlineData(null, 80)]
    [InlineData(12D, 84)]
    public void ImagesAndPdfFilesUseTheStoredWidthsWithoutTheFont(double? columnWidth, double pixels) {
        using ExcelDocument document = Workbook("Missing Font 28b06c8d", 11, 16, baseWidth: 10, columnWidth: columnWidth);

        Assert.Equal(pixels, document.Sheets[0].Range("A1:B2").CreateVisualSnapshot(new ExcelImageExportOptions { DefaultColumnWidth = OfficeLength.Pixels(30) }).Columns[0].Width);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(pixels * 72D / 96D, letters.Single(letter => letter.Value == "R").StartBaseLine.X - letters.Single(letter => letter.Value == "L").StartBaseLine.X, 1);
    }

    // Sizes read from Excel at 96 DPI, for sheets that state none.
    [Theory]
    [InlineData("Calibri", 14, 25, 88)]
    [InlineData("Arial", 10, 17, 64)]
    [InlineData("Times New Roman", 12, 21, 72)]
    [InlineData("Segoe UI", 9, 16, 56)]
    [InlineData("Aptos", 11, 20, 72)]
    [InlineData("Georgia", 20, 34, 152)]
    public void UnstatedSizesAreTheOnesOfExcel(string font, double size, double rowPixels, double columnPixels) {
        using ExcelDocument document = Workbook(font, size, null);

        ExcelRangeVisualInfo image = document.Sheets[0].Range("A1:B2").CreateVisualSnapshot(new ExcelImageExportOptions());

        Assert.Equal(columnPixels, image.Columns[0].Width);
        // Only rows with cells take the height of the font.
        Assert.Equal(new[] { rowPixels, 20D }, image.Rows.Select(row => row.Height));
    }

    // Points between two cells in PDF files that Excel made at 600 DPI. Digits of Open Sans are narrower in print than on the screen.
    [Theory]
    [InlineData("Calibri", 11, 15, 51.57, 14.52)]
    [InlineData("Aptos Narrow", 11, 15, 51.57, 15.24)]
    [InlineData("Arial", 10, 12.75, 50.47, 12.36)]
    [InlineData("Open Sans", 11, 16.5, 56.52, 16.68)]
    public void PdfFilesHaveThePrintedSizesOfExcel(string font, double size, double rowHeight, double columnPoints, double rowPoints) {
        using ExcelDocument document = Workbook(font, size, rowHeight);
        document.Sheets[0].Cell(11, 1).Value("D");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());

        var letters = pdf.GetPage(1).Letters.ToDictionary(letter => letter.Value, letter => letter.StartBaseLine);
        Assert.Equal(columnPoints, letters["R"].X - letters["L"].X, 1);
        Assert.Equal(rowPoints * 10D, letters["L"].Y - letters["D"].Y, 0);
    }

    [Theory]
    [InlineData(ExcelPdfWorksheetFeatures.RowHeights)]
    [InlineData(ExcelPdfWorksheetFeatures.ColumnWidths)]
    public void PdfColumnsAndRowsHaveTheirPrintedSizesWithoutEachOther(ExcelPdfWorksheetFeatures leftOut) {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        document.Sheets[0].Cell(11, 1).Value("D");

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions { WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~leftOut }).ToBytes());

        var letters = pdf.GetPage(1).Letters.ToDictionary(letter => letter.Value, letter => letter.StartBaseLine);
        if (leftOut == ExcelPdfWorksheetFeatures.RowHeights) Assert.Equal(51.57D, letters["R"].X - letters["L"].X, 1);
        else Assert.Equal(145.2D, letters["L"].Y - letters["D"].Y, 0);
    }

    [Fact]
    public void AChartInTwoPrintAreasHasTheSizeItHasInOne() {
        using ExcelDocument document = Workbook("Calibri", 11, 15, chartOverFittedRow: true);

        // The text of the last page, which has the cells A1:F10 and the chart.
        (string, double, double)[] Text(string areas) {
            document.Sheets[0].PageSetup.PrintArea = areas;
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
            return pdf.GetPage(pdf.NumberOfPages).Letters.Select(letter => (letter.Value, Math.Round(letter.StartBaseLine.X, 1), Math.Round(letter.StartBaseLine.Y, 1))).ToArray();
        }

        Assert.Equal(Text("A1:F10"), Text("A1:F9,A1:F10"));
    }

    // Excel anchors a shape on its side to the cells that it covers.
    [Fact]
    public void AShapeOnItsSideCoversThePrintedCells() {
        static (double Width, double Height) Size(double rotation) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.CellValue(1, 1, "L");
            sheet.AddShape("B2:C31", new ExcelShapeOptions { Rotation = rotation, Fill = OfficeShapeFill.Solid(OfficeColor.Red) });
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
            var box = pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()!.Value).Single();
            return (box.Width, box.Height);
        }

        (double Width, double Height) upright = Size(0D), turned = Size(90D);

        // The 30 rows are 450 points high on the screen.
        Assert.InRange(upright.Height, 455D, 460D);
        Assert.Equal(upright.Width, turned.Width, 1);
        Assert.Equal(upright.Height, turned.Height, 1);
    }

    [Theory]
    [InlineData(null, 5U, 0.05, 0.05)]
    [InlineData(null, 50U, 0.1, 0.5)]
    [InlineData(95U, null, 0.95, 0.95)]
    [InlineData(null, null, 0.1, 0.9)]
    public void ADataBarKeepsTheLengthsOfItsRule(uint? minimum, uint? maximum, double least, double greatest) {
        var rule = new ExcelConditionalFormat { DataBarMinimumLength = minimum, DataBarMaximumLength = maximum };

        Assert.Equal((0D, least), ExcelConditionalFormatThresholds.GetDataBarGeometry(rule, 1D, 1D, 5D));
        Assert.Equal((0D, greatest), ExcelConditionalFormatThresholds.GetDataBarGeometry(rule, 5D, 1D, 5D));
    }

    [Fact]
    public void ImagesAndPdfFilesFitTheSameRowsToTheirText() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Title").FontSize(OfficeLength.Points(24));
        sheet.Cell(2, 1).Value("one\ntwo\nthree").WrapText();
        sheet.Cell(3, 1).Value("four\nfive").WrapText();
        sheet.SetRowHeight(3, OfficeLength.Points(60));
        sheet.Cell(4, 1).Value("Z");

        ExcelVisualRow[] rows = sheet.Range("A1:B5").CreateVisualSnapshot(new ExcelImageExportOptions()).Rows.ToArray();

        Assert.Equal(new[] { 42D, 60D, 80D, 20D, 20D }, rows.Select(row => row.Height));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        double top = letters.First(letter => letter.Value == "w").StartBaseLine.Y, below = letters.Single(letter => letter.Value == "Z").StartBaseLine.Y;
        // From the middle line of row 2 to row 4: one line more, the 80 pixels of row 3 and one line, which print 3 % lower.
        Assert.InRange((top - below) * 96D / 72D, 110D, 122D);

        // A height chosen for the image is the height of every row without one.
        Assert.Equal(new[] { 30D, 30D, 80D, 30D, 30D }, sheet.Range("A1:B5")
            .CreateVisualSnapshot(new ExcelImageExportOptions { DefaultRowHeight = OfficeLength.Pixels(30) }).Rows.Select(row => row.Height));
    }

    [Fact]
    public void RowsFitCalculatedTextInPdfFilesAndHiddenColumnsShownInImages() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 4).Value("one\ntwo\nthree");
        sheet.Cell(2, 1).Formula("D1").WrapText();
        sheet.Cell(3, 1).Value("Z");
        sheet.Cell(4, 5).Value("A remark that needs several lines in this narrow column").WrapText();
        sheet.SetColumnHidden(5, true);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
        var letters = pdf.GetPage(1).Letters;
        double Baseline(string text) => letters.Single(letter => letter.Value == text).StartBaseLine.Y;
        // From row 1 to row 3 lie one row of three lines and one of one line, which print 121 dots high at 600 DPI.
        Assert.Equal(4D * 14.52D, Baseline("R") - Baseline("Z"), 0);

        ExcelRangeVisualInfo image = sheet.Range("A1:E4").CreateVisualSnapshot(new ExcelImageExportOptions { HiddenContent = ExcelHiddenContent.RowsAndColumns });
        Assert.True(image.Rows[3].Height >= 80D);
    }

    [Fact]
    public void DrawingsCoverTheRowsFittedToTheirText() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        ExcelShape first = sheet.AddShape("A1:B3", new ExcelShapeOptions { Name = "First", Text = "P" });
        ExcelShape last = sheet.AddShape("A5:B5", new ExcelShapeOptions { Name = "Last", Text = "Q" });
        sheet.GroupShapes(new ExcelDrawingObject[] { first, last }, "Both");
        sheet.Cell(2, 1).Value("one\ntwo\nthree").WrapText();

        ExcelRangeVisualInfo image = sheet.Range("A1:C8").CreateVisualSnapshot(new ExcelImageExportOptions());

        ExcelVisualDrawingObject shape = image.DrawingObjects.Single(item => item.Name == "Last");
        // Rows of 140 pixels stretch the group, which was 100 pixels high with this shape at 80.
        Assert.Equal(112D, shape.Y, 0);
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(new ExcelPdfExportOptions()).ToBytes());
        double Baseline(string text) => pdf.GetPage(1).Letters.Single(letter => letter.Value == text).StartBaseLine.Y;
        Assert.InRange(Baseline("P") - Baseline("Q") - shape.Y * 0.75D * 14.52D / 15D, -1D, 1D);
    }

    // A column of 30 characters is 157.5 points wide on the screen and 165.6 in print. Excel fits rows to the first, so 155 points of text take two lines.
    [Fact]
    public void RowsWrapTheirTextAsWideAsOnTheScreen() {
        using ExcelDocument document = Workbook("Arial", 10, 12.75);
        ExcelSheet sheet = document.Sheets[0];
        sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(30));
        sheet.Cell(2, 1).Value("WWWWWWWWWWWWWWW WWWWWWWWWWWWWWW").WrapText();
        sheet.Cell(3, 1).Value("Z");
        // Every letter of this font is half as wide as it is high.
        var options = new ExcelPdfExportOptions {
            PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions().RegisterNamedFontFamily(new OfficeIMO.Pdf.PdfEmbeddedFontFamily("Arial",
                OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())))
        };

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(options).ToBytes());

        double Baseline(string text) => pdf.GetPage(1).Letters.Single(letter => letter.Value == text).StartBaseLine.Y;
        Assert.Equal(3D * 12.36D, Baseline("L") - Baseline("Z"), 0);
    }

    // A digit prints 49 (Aptos) or 47 (Calibri) dots of 600 DPI wide, whether or not the font can be read.
    [Theory]
    [InlineData("Aptos", 117.60)]
    [InlineData("Calibri", 112.80)]
    public void PdfColumnsKeepTheirWidthWithoutTheWorkbookFont(string font, double width) {
        using ExcelDocument document = Workbook(font, 11, 15);
        document.Sheets[0].Cell(1, 3).Value("R");
        document.Sheets[0].SetColumnWidth(2, ExcelColumnWidth.Characters(20));

        foreach (bool systemFonts in new[] { true, false }) {
            var options = new ExcelPdfExportOptions { PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions() };
            if (!systemFonts) options.PdfOptions.ResourcePolicy = OfficeIMO.Pdf.PdfResourcePolicy.CreatePortableDeterministic();
            using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(options).ToBytes());
            double[] places = pdf.GetPage(1).Letters.Where(letter => letter.Value == "R").Select(letter => letter.StartBaseLine.X).ToArray();
            Assert.Equal(width, places[1] - places[0], 0.1D);
        }
    }

    // Excel gives rows with cells 47 pixels at 144 DPI, or 23.5 points, for this font.
    [Fact]
    public void AnUnmeasuredWorkbookFontIsNotCutOff() {
        using ExcelDocument document = Workbook("Calibri", 18, null);

        Assert.InRange(document.Sheets[0].Range("A1:B2").CreateVisualSnapshot(new ExcelImageExportOptions()).Rows[0].Height, 31D, 34D);
    }

    // Every letter of the font given for the PDF is half as wide as it is high, so it wraps the text into fewer lines than installed fonts.
    [Fact]
    public void DrawingsFollowRowsFittedWithTheFontsOfThePdf() {
        const string family = "Missing Font 28b06c8d";
        using ExcelDocument document = Workbook(family, 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(2, 1).Value(string.Concat(Enumerable.Repeat("WWWWWWWW ", 24))).WrapText();
        sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(24));
        ExcelShape whole = AddShape("A1:B4", "P"), part = AddShape("A1:B1", "x");
        AddShape("C1:D4", "Q");
        sheet.GroupShapes(new ExcelDrawingObject[] { whole, part }, "Both");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PdfFont(family)).ToBytes());

        double Baseline(string text) => pdf.GetPage(1).Letters.Single(letter => letter.Value == text).StartBaseLine.Y;
        Assert.InRange(Baseline("P") - Baseline("Q"), -1D, 1D);

        ExcelShape AddShape(string range, string text) => sheet.AddShape(range,
            new ExcelShapeOptions { Name = text, Text = text, TextVerticalAlignment = OfficeTextVerticalAlignment.Bottom });
    }

    [Fact]
    public void AChartFromAHiddenRowEndsWithTheRowsOfThePdf() {
        const string family = "Missing Font 28b06c8d";
        using ExcelDocument document = Workbook(family, 11, 15, chartOverFittedRow: true);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(3, 1).Value(string.Concat(Enumerable.Repeat("WWWWWWWW ", 24))).WrapText();
        sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(24));
        sheet.AddShape("G2:H6", new ExcelShapeOptions { Text = "Q", TextVerticalAlignment = OfficeTextVerticalAlignment.Bottom });
        sheet.SetRowHidden(1, true);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PdfFont(family)).ToBytes());

        // The category stands below the plot, close to the end of the chart in row 6, where the shape ends too.
        var letters = pdf.GetPages().SelectMany(page => page.Letters).ToArray();
        double category = letters.Where(letter => letter.Value == "H").Min(letter => letter.StartBaseLine.Y);
        Assert.InRange(category - letters.Single(letter => letter.Value == "Q").StartBaseLine.Y, -5D, 45D);
    }

    [Fact]
    public void OnlyFormulasInThePrintAreaAreCalculated() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        foreach (int row in new[] { 1, 2, 3 }) sheet.Cell(row, 3).Formula("1+1");

        Assert.Equal(new[] { (1, 3), (3, 3) }, sheet.EvaluateUncachedFormulaDisplayValues(new[] { (1, 3, 1, 3), (3, 3, 3, 3) }).Values.Keys.OrderBy(cell => cell.Row));
    }

    [Fact]
    public void ADefaultHeightSetByHandDoesNotStretchLines() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.SetDefaultRowHeight(OfficeLength.Points(30));
        sheet.Cell(1, 1).Value("one\ntwo\nthree").WrapText();

        Assert.Equal(new[] { 60D, 40D }, sheet.Range("A1:B2").CreateVisualSnapshot(new ExcelImageExportOptions()).Rows.Select(row => row.Height));
    }

    [Fact]
    public void ASizeChosenForTheImageMovesCellsAndDrawingsTogether() {
        using ExcelDocument document = Workbook("Calibri", 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.AddShape("H10:I11", new ExcelShapeOptions { Name = "Shape" });

        ExcelRangeVisualInfo image = sheet.Range("A1:J12").CreateVisualSnapshot(new ExcelImageExportOptions {
            DefaultColumnWidth = OfficeLength.Pixels(90), DefaultRowHeight = OfficeLength.Pixels(30)
        });

        ExcelVisualDrawingObject shape = Assert.Single(image.DrawingObjects);
        Assert.Equal((7 * 90D, 9 * 30D, 180D, 60D), (shape.X, shape.Y, shape.Width, shape.Height));
    }

    [Fact]
    public void GroupedShapesFollowTheFontsOfTheImage() {
        const string family = "Missing Font 28b06c8d";
        using ExcelDocument document = Workbook(family, 20, 26);
        ExcelSheet sheet = document.Sheets[0];
        ExcelShape first = sheet.AddShape("A1:B2", new ExcelShapeOptions { Name = "First" });
        ExcelShape last = sheet.AddShape("E3:F4", new ExcelShapeOptions { Name = "Last" });
        sheet.GroupShapes(new ExcelDrawingObject[] { first, last }, "Both");
        var options = new ExcelImageExportOptions();
        options.Fonts.Add(family, File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fonts", "OfficeIMOBaselineSans-Regular.ttf")));

        ExcelRangeVisualInfo image = sheet.Range("A1:H8").CreateVisualSnapshot(options);

        Assert.NotEqual(64D, image.Columns[0].Width);
        ExcelVisualDrawingObject shape = image.DrawingObjects.Single(item => item.Name == "Last");
        Assert.Equal((image.Columns[4].X, 2 * image.Columns[0].Width), (shape.X, shape.Width));
    }

    // Excel stores the height of a row it fitted without marking it as set by hand, and places drawings by it.
    [Fact]
    public void AChartIsAsHighAsTheRowsUnderItAndStaysInTheImage() {
        using ExcelDocument document = Workbook("Calibri", 11, 15, chartOverFittedRow: true);

        ExcelRangeVisualInfo image = document.Sheets[0].CreateVisualSnapshot(new ExcelImageExportOptions {
            DefaultColumnWidth = OfficeLength.Pixels(150), DefaultRowHeight = OfficeLength.Pixels(60)
        });

        ExcelVisualChart shown = Assert.Single(image.Charts);
        Assert.Equal((5 * 150D, 5 * 60D + 28D), (shown.Width, shown.Height));
        Assert.True(image.Columns.Count >= 5 && image.Rows.Count >= 6);
    }

    // Turned by 40 degrees, the picture of 450 by 40 pixels reaches 160 pixels above and below its centre at 200 pixels.
    [Fact]
    public void ATurnedPictureStaysInTheImage() {
        using ExcelDocument document = ExcelDocument.Load(TurnedPicture());

        ExcelRangeVisualInfo image = document.Sheets[0].CreateVisualSnapshot(new ExcelImageExportOptions { DefaultColumnWidth = OfficeLength.Pixels(150) });

        ExcelVisualImage picture = Assert.Single(image.Images);
        Assert.Equal((450D, 40D), (picture.Width, picture.Height));
        Assert.True(image.Rows[image.Rows.Count - 1].Y + image.Rows[image.Rows.Count - 1].Height >= 359D);
    }

    [Theory]
    [InlineData("3", "2147483646")]
    [InlineData("2147483646", "11")]
    public void ATurnedPictureThatEndsOutsideTheSheetIsMeasuredByItsStoredSize(string endColumn, string endRow) {
        MemoryStream stream = TurnedPicture();
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            Xdr.ToMarker end = package.WorkbookPart!.WorksheetParts.Single().DrawingsPart!.WorksheetDrawing!.Descendants<Xdr.ToMarker>().Single();
            end.ColumnId = new Xdr.ColumnId(endColumn);
            end.RowId = new Xdr.RowId(endRow);
        }
        stream.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(stream);

        ExcelRangeVisualInfo image = document.Sheets[0].CreateVisualSnapshot(new ExcelImageExportOptions());

        Assert.InRange(image.Rows.Count, 11, 100);
        Assert.InRange(image.Columns.Count, 1, 100);
    }

    private static MemoryStream TurnedPicture() {
        var stream = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.CellValue(1, 1, "L");
            sheet.AddImage("A10:C11", Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="),
                new ExcelImageOptions { Rotation = 40, Placement = ExcelDrawingPlacement.MoveAndSize });
            created.Save(stream);
        }
        stream.Position = 0;
        return stream;
    }

    // The hidden row is lower than the picture with the installed font, and higher with the wider letters of the PDF font.
    [Fact]
    public void APictureStaysWhenItsHiddenRowIsHigherWithTheFontsOfThePdf() {
        const string family = "Missing Font 28b06c8d";
        using ExcelDocument document = Workbook(family, 11, 15);
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(2, 1).Value(string.Concat(Enumerable.Repeat("iiiiiiii ", 40))).WrapText();
        sheet.SetColumnWidth(1, ExcelColumnWidth.Characters(24));
        sheet.Cell(3, 1).Value("Z");
        sheet.AddImage(2, 1, Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="),
            new ExcelImageOptions { Width = OfficeLength.Pixels(20), Height = OfficeLength.Pixels(280) });
        sheet.SetRowHidden(2, true);

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(document.ToPdf(PdfFont(family)).ToBytes());

        Assert.True(Assert.Single(pdf.GetPages().SelectMany(page => page.GetImages())).BoundingBox.Height > 1D);
    }

    private static ExcelPdfExportOptions PdfFont(string replacedFamily) => new() {
        PdfOptions = new OfficeIMO.Pdf.PdfCreateOptions()
            .RegisterNamedFontFamily(new OfficeIMO.Pdf.PdfEmbeddedFontFamily("Narrow",
                OfficeIMO.TestAssets.ManagedTextShapingTestAssets.CreateFontWithDistinctGlyphs(Enumerable.Range(32, 95).ToArray())))
            .RegisterFontFamilySubstitution(replacedFamily, "Narrow", OfficeIMO.Pdf.PdfFontFamilySubstitutionImpact.LayoutSensitive)
    };

    private static ExcelDocument Workbook(string font, double size, double? rowHeight, uint? baseWidth = null, double? columnWidth = null, bool chartOverFittedRow = false) {
        var stream = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet sheet = created.AddSheet("Data");
            sheet.CellValue(1, 1, "L");
            sheet.CellValue(1, 2, "R");
            if (chartOverFittedRow) {
                sheet.CellValue(2, 1, "Heading");
                sheet.CellValue(2, 2, 4);
                sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { Row = 1, Column = 1 });
            }
            created.Save(stream);
        }
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            X.Font first = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.Fonts!.Elements<X.Font>().First();
            first.RemoveAllChildren();
            first.Append(new X.FontSize { Val = size }, new X.FontName { Val = font });
            X.Worksheet worksheet = package.WorkbookPart.WorksheetParts.First(part => part.Worksheet!.Descendants<X.Cell>().Any(cell => cell.CellReference == "B1")).Worksheet!;
            worksheet.RemoveAllChildren<X.SheetFormatProperties>();
            var format = new X.SheetFormatProperties();
            if (rowHeight is double height) format.DefaultRowHeight = height;
            if (baseWidth is uint characters) format.BaseColumnWidth = characters;
            worksheet.InsertBefore(format, worksheet.GetFirstChild<X.SheetData>());
            if (columnWidth is double width) worksheet.InsertBefore(new X.Columns(new X.Column { Min = 1U, Max = 1U, Width = width }), worksheet.GetFirstChild<X.SheetData>());
            if (chartOverFittedRow) {
                worksheet.Descendants<X.Row>().Single(row => row.RowIndex! == 2U).Height = 21D;
                Xdr.WorksheetDrawing drawing = worksheet.WorksheetPart!.DrawingsPart!.WorksheetDrawing!;
                var frame = drawing.Descendants<Xdr.GraphicFrame>().Single();
                drawing.RemoveAllChildren();
                frame.Remove();
                drawing.Append(new Xdr.TwoCellAnchor(
                    new Xdr.FromMarker(new Xdr.ColumnId("0"), new Xdr.ColumnOffset("0"), new Xdr.RowId("0"), new Xdr.RowOffset("0")),
                    new Xdr.ToMarker(new Xdr.ColumnId("5"), new Xdr.ColumnOffset("0"), new Xdr.RowId("6"), new Xdr.RowOffset("0")),
                    frame, new Xdr.ClientData()));
            }
        }
        stream.Position = 0;
        return ExcelDocument.Load(stream);
    }
}
