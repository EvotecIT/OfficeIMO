using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Html;
using OfficeIMO.Excel.Utilities;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using UglyToad.PdfPig.Content;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xls)]
    [InlineData(ExcelFileFormat.Xlsb)]
    public void MixedCellFormattingReachesEveryExport(ExcelFileFormat format) {
        using ExcelDocument source = ExcelDocument.Create();
        ExcelSheet sheet = source.AddSheet("Mixed");
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(60));
        ExcelCell cell = sheet.Cell(1, 1);
        cell.Value("MARKER");
        cell.FontFamily = "Arial";
        cell.FontSize = OfficeLength.Points(14);
        cell.Bold = true;
        cell.Color = OfficeColor.Red;
        // Excel stores the whole font of a run and leaves out what is off, so "calm" is neither bold nor red.
        const string font = "<sz val=\"11\"/><rFont val=\"Arial\"/><family val=\"2\"/>";
        byte[] authored = ReplaceMarkerWithRuns(source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }),
            "<r><t xml:space=\"preserve\">Alert </t></r>"
            + $"<r><rPr>{font}</rPr><t>calm</t></r>"
            + "<r><t xml:space=\"preserve\"> again </t></r>"
            + $"<r><rPr><strike/>{font}</rPr><t>struck</t></r>"
            + $"<r><rPr>{font}<color theme=\"4\" tint=\"-0.25\"/></rPr><t>tinted</t></r>");
        using ExcelDocument workbook = ExcelDocument.Load(new MemoryStream(authored));
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook.ToBytes(new ExcelSaveOptions { Format = format })));

        IReadOnlyList<ExcelRichTextRun> runs = document.Sheets[0].Cell(1, 1).GetRichText();
        Assert.True(runs.Single(run => run.Text == "struck").Strikethrough);
        OfficeColor accent = document.ResolveColor(OfficeColor.Accent1)!.Value;
        OfficeColor tinted = ExcelColor.FromArgb(ExcelThemeColorResolver.ApplySpreadsheetTint(accent.ToArgbHex(), -0.25D))!.Value;
        Assert.Equal(tinted, runs.Single(run => run.Text == "tinted").Color);

        using (PdfPigDocument pdf = OpenWorksheetPdf(document)) {
            AssertWord("Alert", bold: true, OfficeColor.Red, 14D);
            AssertWord("calm", bold: false, OfficeColor.Black, 11D);
            AssertWord("again", bold: true, OfficeColor.Red, 14D);

            void AssertWord(string text, bool bold, OfficeColor color, double size) {
                Letter letter = pdf.GetPage(1).GetWords().Single(word => word.Text == text).Letters[0];
                Assert.Equal(bold, letter.FontName!.Contains("Bold", StringComparison.OrdinalIgnoreCase));
                Assert.Equal(size, letter.PointSize, 1);
                var (r, g, b) = letter.Color.ToRGBValues();
                Assert.Equal((color.R, color.G, color.B), ((byte)Math.Round(r * 255), (byte)Math.Round(g * 255), (byte)Math.Round(b * 255)));
            }
        }

        string calm = Regex.Match(document.ToHtml(), "<span([^>]*)>calm</span>").Value;
        Assert.Contains("font-weight:normal", calm, StringComparison.Ordinal);
        Assert.Contains("color:#000000", calm, StringComparison.OrdinalIgnoreCase);
        ExcelVisualTextRun visual = document.Sheets[0].Range("A1:A1").CreateVisualSnapshot().Cells.Single().RichTextRuns.Single(run => run.Text == "calm");
        Assert.True(visual.BoldSpecified && !visual.Bold);
        Assert.EndsWith("000000", visual.FontColorArgb, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_SymbolsOfARunAreDrawnLikeThoseOfAWholeCell(bool installedFonts) {
        IReadOnlyList<Letter> run = Export(cell => cell.RichText(new ExcelRichTextRun("Done\u00FC"),
            new ExcelRichTextRun("\u00FC") { FontFamily = "Wingdings" }, new ExcelRichTextRun("ok")));
        IReadOnlyList<Letter> whole = Export(cell => {
            cell.Value("\u00FC");
            cell.FontFamily = "Wingdings";
        });

        // The code becomes a check mark where a font for it is installed; "Done\u00FC" is ordinary text either way.
        Letter symbol = Assert.Single(whole);
        Assert.Equal("Done\u00FC" + symbol.Value + "ok", string.Concat(run.Select(letter => letter.Value)));
        Assert.Equal(FontOf(symbol), FontOf(run[5]));

        // An embedded subset starts with a tag of its own.
        static string FontOf(Letter letter) => letter.FontName!.Split('+').Last();

        IReadOnlyList<Letter> Export(Action<ExcelCell> write) {
            using ExcelDocument document = ExcelDocument.Create();
            write(document.AddSheet("Symbols").Cell(1, 1));
            var options = new ExcelPdfExportOptions();
            options.PdfOptions.ResourcePolicy.AllowDocumentFontEmbedding = installedFonts;
            using PdfPigDocument pdf = OpenWorksheetPdf(document, options);
            return pdf.GetPage(1).Letters.ToList();
        }
    }

    [Theory]
    [InlineData(90, 0, 1)]
    [InlineData(45, 1, 1)]
    [InlineData(135, 1, -1)]
    [InlineData(180, 0, -1)]
    [InlineData(255, 0, -1)]
    public void SaveAsPdf_RotatedCellTextFollowsItsAngle(int rotation, int across, int up) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Rotated");
        sheet.RowHeight(1, OfficeLength.Points(120));
        ExcelCell cell = sheet.Cell(1, 1);
        cell.RichText(new ExcelRichTextRun("HE"), new ExcelRichTextRun("NH") { Bold = true });
        cell.TextRotation = rotation;
        sheet.Cell(2, 1).Value("Below");

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        List<Letter> letters = pdf.GetPage(1).Letters.Where(letter => letter.Value is "H" or "E" or "N").ToList();

        Assert.Equal("HENH", string.Concat(letters.Select(letter => letter.Value)));
        Assert.Contains("Bold", letters[3].FontName!, StringComparison.OrdinalIgnoreCase);
        double dx = letters[3].StartBaseLine.X - letters[0].StartBaseLine.X, dy = letters[3].StartBaseLine.Y - letters[0].StartBaseLine.Y;
        Assert.Equal(across, Math.Abs(dx) < 1D ? 0 : Math.Sign(dx));
        Assert.Equal(up, Math.Abs(dy) < 1D ? 0 : Math.Sign(dy));
    }

    [Fact]
    public void SaveAsPdf_SlantedHeadingRunsPastTheLastColumnUnlessThePrintAreaEndsThere() {
        int own = RightmostRed("Hi", printArea: false), open = RightmostRed("A long slanted heading", printArea: false);
        int cut = RightmostRed("A long slanted heading", printArea: true);

        Assert.True(open > cut + 30, $"open {open}, cut {cut}");
        Assert.True(cut > own, $"cut {cut}, own {own}");

        static int RightmostRed(string text, bool printArea) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Slanted");
            sheet.RowHeight(1, OfficeLength.Points(120));
            ExcelCell cell = sheet.Cell(1, 1);
            cell.Value(text);
            cell.Color = OfficeColor.Red;
            cell.TextRotation = 30;
            if (printArea) sheet.PageSetup.PrintArea = "A1";
            byte[] pdf = document.ToPdf(new ExcelPdfExportOptions()).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            Assert.True(OfficePngReader.TryDecode(OfficeIMO.Pdf.PdfPageImageRenderer.RenderPageAsPng(pdf, scale: 1D), out OfficeRasterImage? image));
            return Enumerable.Range(0, image!.Width).Last(x => Enumerable.Range(0, image.Height)
                .Any(y => image.GetPixel(x, y) is { R: > 200, G: < 120, B: < 120 }));
        }
    }

    [Fact]
    public void SaveAsPdf_SlantedCellKeepsEveryLine() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Lines");
        ExcelCell cell = sheet.Cell(1, 1);
        cell.Value("First\nSecond");
        cell.TextRotation = 45;

        using PdfPigDocument pdf = OpenWorksheetPdf(document);

        string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.Contains("First", text, StringComparison.Ordinal);
        Assert.Contains("Second", text, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ResolvesFontsUsedOnlyByRuns() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Fonts");
        sheet.Cell(1, 1).RichText(new ExcelRichTextRun("plain "), new ExcelRichTextRun("special") { FontFamily = "Narrative Test Face" });

        // A font that is not available is reported, as it is for a cell style.
        using var stream = new MemoryStream();
        Assert.Contains(document.SaveAsPdf(stream).Diagnostics, diagnostic => diagnostic.Message.Contains("Narrative Test Face", StringComparison.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_LargeRunSetsTheAutomaticRowHeight() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Height");
        sheet.Cell(1, 1).RichText(new ExcelRichTextRun("small "), new ExcelRichTextRun("BIG") { FontSize = OfficeLength.Points(40) });
        sheet.Cell(2, 1).Value("Below");

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        List<Word> words = pdf.GetPage(1).GetWords().ToList();

        Assert.Equal(40D, words.Single(word => word.Text == "BIG").Letters[0].PointSize, 1);
        Assert.True(words.Single(word => word.Text == "BIG").BoundingBox.Bottom > words.Single(word => word.Text == "Below").BoundingBox.Top);
        Assert.Empty(ConvertAndCollectClippedCells(document));
    }

    [Fact]
    public void SaveAsPdf_LargeRunSizesOnlyItsOwnLineOfALongWord() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Long");
        ExcelCell cell = sheet.Cell(1, 1);
        cell.RichText(new ExcelRichTextRun("A") { FontSize = OfficeLength.Points(40) }, new ExcelRichTextRun(new string('c', 70)));
        cell.WrapText = true;
        cell.VerticalAlignment = ExcelVerticalAlignment.Top;
        sheet.Cell(2, 1).Value("Below");

        using PdfPigDocument pdf = OpenWorksheetPdf(document);
        IReadOnlyList<Letter> letters = pdf.GetPage(1).Letters;

        Assert.Empty(ConvertAndCollectClippedCells(document));
        // Nine lines sized for the large letter would take more than 400 points.
        double height = letters.First(letter => letter.Value == "A").StartBaseLine.Y - letters.First(letter => letter.Value == "B").StartBaseLine.Y;
        Assert.InRange(height, 80D, 200D);
    }

    [Fact]
    public void SaveAsPdf_LinesOfSmallRunsAreNotClipped() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelCell cell = document.AddSheet("Small").Cell(1, 1);
        cell.RichText(new ExcelRichTextRun("one\ntwo\nthree\n") { FontSize = OfficeLength.Points(6) },
            new ExcelRichTextRun("four\nfive") { FontSize = OfficeLength.Points(6), Bold = true });
        cell.WrapText = true;

        Assert.Empty(ConvertAndCollectClippedCells(document));
    }

    [Theory]
    [InlineData(90)]
    [InlineData(45)]
    public void SaveAsPdf_RotatedMergeContinuesOnTheNextPage(int rotation) {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Merge");
        for (int row = 1; row <= 3; row++) sheet.RowHeight(row, OfficeLength.Points(300));
        ExcelCell cell = sheet.Cell(1, 1);
        cell.RichText(new ExcelRichTextRun(string.Concat(Enumerable.Repeat("HEN", 20))) { Italic = true }, new ExcelRichTextRun("Z") { Bold = true });
        cell.TextRotation = rotation;
        cell.VerticalAlignment = ExcelVerticalAlignment.Center;
        sheet.Range("A1:A3").Merge();

        using PdfPigDocument pdf = OpenWorksheetPdf(document);

        Assert.Equal(2, pdf.NumberOfPages);
        Letter first = pdf.GetPage(1).Letters[0], next = pdf.GetPage(1).Letters[1], continued = pdf.GetPage(2).Letters[0];
        Assert.True(next.StartBaseLine.Y > first.StartBaseLine.Y + 1D);
        // The second page shows the same text two rows further down.
        Assert.Equal(600D * PrintedRowScale, continued.StartBaseLine.Y - first.StartBaseLine.Y, 0);
        Assert.Equal(first.StartBaseLine.X, continued.StartBaseLine.X, 0);
        Assert.Contains("Bold", pdf.GetPage(2).Letters.Single(letter => letter.Value == "Z").FontName!, StringComparison.OrdinalIgnoreCase);
    }

    [Theory]
    [InlineData(90, false)]
    [InlineData(180, false)]
    [InlineData(45, false)]
    [InlineData(255, false)]
    [InlineData(90, true)]
    [InlineData(45, true)]
    public void SaveAsPdf_RotatedCellTextKeepsItsInsets(int rotation, bool centered) {
        (double left, double top) = FindText(null);
        (double insetLeft, double insetTop) = FindText((_, _, _) => (9D, 20D, 0D, 0D));

        // The inset replaces the usual space of a few points at the ends of a line.
        // Centred text moves with the middle of the space that is left.
        Assert.InRange(top - insetTop, centered ? 9.5D : 16D, centered ? 10.5D : 20.5D);
        Assert.InRange(insetLeft - left, centered ? 4D : 5D, centered ? 5D : 9.5D);

        (double Left, double Top) FindText(Func<string, int, int, (double Left, double Top, double Right, double Bottom)?>? insets) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Insets");
            sheet.RowHeight(1, OfficeLength.Points(120));
            ExcelCell cell = sheet.Cell(1, 1);
            cell.Value("HEN");
            cell.TextRotation = rotation;
            cell.VerticalAlignment = centered ? ExcelVerticalAlignment.Center : ExcelVerticalAlignment.Top;
            cell.HorizontalAlignment = centered ? ExcelHorizontalAlignment.Center : ExcelHorizontalAlignment.Left;
            using var stream = new MemoryStream();
            document.SaveAsPdf(stream, new ExcelPdfExportOptions { WorksheetCellInsets = insets });
            using PdfPigDocument pdf = PdfPigDocument.Open(stream.ToArray());
            var boxes = pdf.GetPage(1).Letters.Select(letter => letter.BoundingBox).SelectMany(box => new[] { box.TopLeft, box.TopRight, box.BottomLeft, box.BottomRight }).ToList();
            return (boxes.Min(point => point.X), boxes.Max(point => point.Y));
        }
    }

    [Fact]
    public void ImageExportPlacesTheNextRunAfterTheWidthOfBoldText() {
        Assert.True(NextRunX(bold: true) > NextRunX(bold: false) + 1D);

        static double NextRunX(bool bold) {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Widths");
            sheet.ColumnWidth(1, ExcelColumnWidth.Characters(60));
            sheet.Cell(1, 1).RichText(new ExcelRichTextRun("minimum bold wording") { Bold = bold }, new ExcelRichTextRun("next") { Italic = true });
            string svg = Encoding.UTF8.GetString(sheet.Range("A1:A1").ToImage(new ExcelImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
            Match next = Regex.Match(svg, "<text\\b[^>]*\\bx=\"([0-9.]+)\"[^>]*>next</text>");
            Assert.True(next.Success, svg);
            return double.Parse(next.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        }
    }

    [Theory]
    [InlineData(ExcelFileFormat.Xlsx)]
    [InlineData(ExcelFileFormat.Xls)]
    public void LineBreakSplitBetweenRunsIsOneLineBreak(ExcelFileFormat format) {
        Assert.Equal(LineDistance("One\n", "Two"), LineDistance("One_x000D_", "\nTwo"), 1);

        double LineDistance(string first, string second) {
            using ExcelDocument source = ExcelDocument.Create();
            ExcelSheet sheet = source.AddSheet("Lines");
            sheet.Cell(1, 1).Value("MARKER").SetWrapText(true);
            byte[] authored = ReplaceMarkerWithRuns(source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsx }),
                $"<r><t xml:space=\"preserve\">{first}</t></r><r><rPr><b/><sz val=\"11\"/></rPr><t xml:space=\"preserve\">{second}</t></r>");
            using ExcelDocument workbook = ExcelDocument.Load(new MemoryStream(authored));
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(workbook.ToBytes(new ExcelSaveOptions { Format = format })));
            Assert.Equal(2, document.Sheets[0].Cell(1, 1).GetRichText().Count);
            using PdfPigDocument pdf = OpenWorksheetPdf(document);
            Word[] words = pdf.GetPage(1).GetWords().ToArray();
            return words.Single(word => word.Text == "One").BoundingBox.Bottom - words.Single(word => word.Text == "Two").BoundingBox.Bottom;
        }
    }

    private static byte[] ReplaceMarkerWithRuns(byte[] workbook, string runs) {
        using var package = new MemoryStream();
        package.Write(workbook, 0, workbook.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            foreach (ZipArchiveEntry entry in archive.Entries.Where(entry => entry.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToList()) {
                XDocument part;
                using (Stream input = entry.Open()) part = XDocument.Load(input);
                XElement? marker = part.Descendants().SingleOrDefault(element => element.Name.LocalName == "t" && element.Value == "MARKER");
                if (marker == null) continue;
                marker.ReplaceWith(XElement.Parse($"<si xmlns=\"{marker.Name.NamespaceName}\">{runs}</si>").Elements());
                using Stream output = entry.Open();
                output.SetLength(0);
                part.Save(output);
            }
        }
        return package.ToArray();
    }
}
