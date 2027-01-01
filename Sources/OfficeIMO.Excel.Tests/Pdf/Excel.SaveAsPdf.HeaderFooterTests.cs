using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using System.Globalization;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Excel {

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Worksheet_HeaderFooter_Text_Zones() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooter.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Dashboard" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Metric");
            sheet.Cell(2, 1).Value("HeaderFooterBody");
            sheet.PageSetup.Header.Left.Text = "Left Header";
            sheet.PageSetup.Header.Center.Text = "Dashboard Header";
            sheet.PageSetup.Header.Right.Text = "Page &P of &N";
            sheet.PageSetup.Footer.Left.Text = "Sheet &A";
            sheet.PageSetup.Footer.Right.Text = "Right Footer";
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Left Header", text);
        Assert.Contains("Dashboard Header", text);
        Assert.Contains("Page 1 of 1", text);
        Assert.Contains("Sheet Dashboard", text);
        Assert.Contains("Right Footer", text);
        Assert.Contains("HeaderFooterBody", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Worksheet_HeaderFooter_DateTime_And_File_Fields() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterFields.xlsx");
        DateTime printedAt = new DateTime(2026, 5, 31, 14, 35, 0);

        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            HeaderFooterDateTimeProvider = () => printedAt,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(1800),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
        };

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Dashboard" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("HeaderFooterFieldBody");
            sheet.PageSetup.Header.Left.Text = "Printed &D &T Dir &Z File &F";
            sheet.PageSetup.Footer.Right.Text = "Page &P of &N";
            document.Save();

            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Printed " + printedAt.ToString("d", CultureInfo.CurrentCulture), text);
        Assert.Contains(NormalizePdfTextSpaces(printedAt.ToString("t", CultureInfo.CurrentCulture)), NormalizePdfTextSpaces(text));
        Assert.Contains("Dir " + Path.GetDirectoryName(Path.GetFullPath(workbookPath)), text);
        Assert.Contains("File " + Path.GetFileName(workbookPath), text);
        Assert.Contains("Page 1 of 1", text);
        Assert.Contains("HeaderFooterFieldBody", text);
        Assert.DoesNotContain(options.Warnings, warning => warning.Feature == "WorksheetHeaderFooterField");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_NonWinAnsi_Dynamic_File_Field() {
        string workbookPath = Path.Combine(_directoryWithFiles, "Zażółć-Źródło.xlsx");
        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(720),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
        };

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Dashboard" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("DynamicHeaderFooterBody");
            sheet.PageSetup.Header.Center.Text = "Source &F";
            document.Save();

            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Source " + Path.GetFileName(workbookPath), text);
        Assert.Contains("DynamicHeaderFooterBody", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Simple_Worksheet_HeaderFooter_Formatting() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterFormatting.xlsx");

        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
        };

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Formatting" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("HeaderFooterFormattingBody");
            sheet.PageSetup.Header.Center.Text = "&\"Arial,Bold\"&18&KFF0000Styled Header";
            sheet.PageSetup.Footer.Center.Text = "&\"Times New Roman,Italic\"&10&K0000FFStyled Footer";
            document.Save();

            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Styled Header", text);
        Assert.Contains("Styled Footer", text);
        Assert.Contains("HeaderFooterFormattingBody", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("1 0 0 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0 0 1 rg", rawPdf, StringComparison.Ordinal);
        Assert.Matches("Helvetica-Bold|Arial-Bold|Aptos-Bold|Calibri-Bold|LiberationSans-Bold|DejaVuSans-Bold", rawPdf);
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Times-Italic", "TimesNewRoman-Italic", "LiberationSerif-Italic", "DejaVuSerif-Italic");
        Assert.Contains(" 18 Tf", rawPdf, StringComparison.Ordinal);
        Assert.Contains(" 10 Tf", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain(options.Warnings, warning => warning.Feature == "worksheet-header-footer-formatting");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Office_HeaderFooter_Font_Aliases() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterFontAliases.xlsx");

        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
        };

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "FontAliases" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("HeaderFooterFontAliasBody");
            sheet.PageSetup.Header.Center.Text = "&\"Aptos,Bold\"Alias Header";
            sheet.PageSetup.Footer.Center.Text = "&\"Consolas,Italic\"Alias Footer";
            document.Save();

            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Alias Header", text);
        Assert.Contains("Alias Footer", text);
        Assert.Contains("HeaderFooterFontAliasBody", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Matches("Helvetica-Bold|Arial-Bold|Aptos-Bold|Calibri-Bold|LiberationSans-Bold|DejaVuSans-Bold", rawPdf);
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Courier-Oblique", "CourierNew-Italic", "Consolas-Italic", "LiberationMono-Italic", "DejaVuSansMono-Italic");
        Assert.DoesNotContain(options.Warnings, warning => warning.Feature == "worksheet-header-footer-formatting");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Uses_Registered_Named_HeaderFooter_Fonts() {
        const string familyName = "Studio Serif";
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterNamedFont.xlsx");
        var options = new ExcelPdfExportOptions {
            PdfOptions = new PdfCore.PdfCreateOptions {
                    CompressContentStreams = false
                }
                .RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(
                    familyName,
                    OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont())),
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
        };

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "NamedFont" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("NamedHeaderFooterBody");
            sheet.PageSetup.Header.Center.Text = "&\"Studio Serif,Bold\"Named Header";
            sheet.PageSetup.Footer.Center.Text = "&\"Studio Serif,Italic\"Named Footer";
            document.Save();

            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Named Header", text);
        Assert.Contains("Named Footer", text);
        Assert.Contains("NamedHeaderFooterBody", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("StudioSerif-Bold"), rawPdf);
        Assert.Matches(@"/BaseFont /(?:[A-Z]{6}\+)?" + System.Text.RegularExpressions.Regex.Escape("StudioSerif-Italic"), rawPdf);
        Assert.DoesNotContain(options.Warnings, warning => warning.Feature == "WorksheetFontSubstitution");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_DoesNotReserve_Escaped_HeaderFooter_Font_Tokens() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterEscapedFontToken.xlsx");

        var options = new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0,
            PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
            Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54)),
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
        };

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "EscapedFontToken" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("EscapedHeaderFooterBody");
            sheet.PageSetup.Header.Center.Text = "&&\"Times New Roman\" Literal Header";
            document.Save();

            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("\"Times New Roman\" Literal Header", text);
        Assert.Contains("EscapedHeaderFooterBody", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.DoesNotContain("TimesNewRoman", rawPdf, StringComparison.Ordinal);
        Assert.DoesNotContain("/Times-Roman", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_FormatsEachPartOfAHeader() {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Parts" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Body");
        sheet.PageSetup.Header.Left.Text = "Plain";
        sheet.PageSetup.Header.Center.Text = "&\"-,Bold\"&16Annual &\"-,Regular\"&KFF0000report &P";
        sheet.PageSetup.Header.Right.Text = "&UUnder";

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions());

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "worksheet-header-footer-formatting" || warning.Code == "font-family-substitution" && warning.Message.Contains("'-'"));
        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(result.ToBytes()));
        var words = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0]);
        Assert.Equal(11D, words["Plain"].PointSize, 1);
        Assert.Equal(16D, words["Annual"].PointSize, 1);
        Assert.Contains("Bold", words["Annual"].FontName);
        Assert.Equal(16D, words["report"].PointSize, 1);
        Assert.DoesNotContain("Bold", words["report"].FontName);
        Assert.Equal((1D, 0D, 0D), ToRgb(words["1"]));
        Assert.Equal((0D, 0D, 0D), ToRgb(words["Annual"]));

        static (double, double, double) ToRgb(UglyToad.PdfPig.Content.Letter letter) {
            var color = letter.Color.ToRGBValues();
            return ((double)color.r, (double)color.g, (double)color.b);
        }
    }

    // Text of one formatting is a plain line in the PDF, and other text is set piece by piece.
    [Theory]
    [InlineData("&CMiddle")]
    [InlineData("&C&14Middle")]
    public void SaveAsPdf_ExcelWorkbook_KeepsHeaderAndFooterTextAroundTabs(string center) {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Tabs" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Body");
        sheet.PageSetup.Header.Left.Text = "First\tSecond";
        sheet.PageSetup.Header.Center.Text = center.Substring(2);
        sheet.PageSetup.Footer.Left.Text = "Third\tFourth";
        sheet.PageSetup.Footer.Center.Text = center.Substring(2);

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        string[] words = pdf.GetPage(1).GetWords().Select(word => word.Text).ToArray();
        Assert.All(new[] { "First", "Second", "Third", "Fourth" }, word => Assert.Contains(word, words));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_ScalesTheLinesOfFormattedHeadersAndFooters() {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Lines" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Body");
        sheet.PageSetup.Scale = 50;
        sheet.PageSetup.Header.Left.Text = "&Uone\ntwo";
        sheet.PageSetup.Footer.Left.Text = "&Uthree\nfour";

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        var lines = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        // A line of Aptos at half of 11 points, and the gap between lines.
        Assert.Equal(8.2D, lines["one"] - lines["two"], 1);
        Assert.Equal(8.2D, lines["three"] - lines["four"], 1);
    }

    [Theory]
    [InlineData(true, 5.5D, 7D)]
    [InlineData(false, 11D, 14D)]
    public void SaveAsPdf_ExcelWorkbook_ScalesHeadersWithTheSheet(bool scales, double side, double center) {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Scaled" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Body");
        sheet.PageSetup.Scale = 50;
        sheet.PageSetup.ScaleHeaderFooterWithDocument = scales;
        sheet.PageSetup.Header.Left.Text = "Side";
        sheet.PageSetup.Header.Center.Text = "&14Center";
        sheet.PageSetup.Footer.Left.Text = "Low";

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToDictionary(word => word.Text, word => word.Letters[0]);
        Assert.Equal(side, words["Side"].PointSize, 1);
        Assert.Equal(center, words["Center"].PointSize, 1);
        // The tops of all sections are 0.3 inches from the edge, so larger text has a lower baseline. The ascent of Aptos is 1.01 and its descent 0.275.
        Assert.Equal((center - side) * 1.01D, words["Side"].StartBaseLine.Y - words["Center"].StartBaseLine.Y, 0.1D);
        Assert.InRange(page.Height - 21.6D - 0.95D - side * 1.01D - words["Side"].StartBaseLine.Y, -0.1D, 0.1D);
        Assert.InRange(words["Low"].StartBaseLine.Y - 21.6D - 1.9D - side * 0.28D, -0.1D, 0.1D);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_PlacesTheLineAfterASubscriptByItsOwnSize() {
        double Distance(string header) {
            using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Lines" });
            document.Sheets[0].Cell(1, 1).Value("Body");
            document.Sheets[0].PageSetup.Header.Left.Text = header;
            using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));
            var baselines = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
            return baselines["Body"] - baselines["Second"];
        }

        Assert.Equal(Distance("&24First\n&11Second"), Distance("&24&YFirst\n&Y&11Second"), 1);
    }

    // Header text starts at the same height in all sections, so only the size of a section's first line counts. Footer text ends
    // at the same height, so there the last line counts.
    [Theory]
    [InlineData("&11First\n&24Second", false)]
    [InlineData("&24First\n&11Second", true)]
    public void SaveAsPdf_ExcelWorkbook_PlacesHeadersByTheirFirstLineAndFootersByTheirLast(string left, bool firstIsLarger) {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Sizes" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Body");
        sheet.PageSetup.Header.Left.Text = left;
        sheet.PageSetup.Header.Right.Text = "&11Right";
        sheet.PageSetup.Footer.Left.Text = "&11Third\n&11Fourth\n&24Fifth";
        sheet.PageSetup.Footer.Right.Text = "&11Low";

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        var page = pdf.GetPage(1);
        var fromMargin = page.GetWords().ToDictionary(word => word.Text, word => page.Height - 0.3D * 72D - word.Letters[0].StartBaseLine.Y);
        Assert.InRange(fromMargin["Right"], 9D, 13D);
        if (firstIsLarger) Assert.InRange(fromMargin["First"] - fromMargin["Right"], 10D, 15D);
        // A section of one line starts almost a point lower than one of several lines.
        else Assert.Equal(fromMargin["Right"] - 0.95D, fromMargin["First"], 1);
        Assert.InRange(fromMargin["Low"] - fromMargin["Fifth"], 2D, 5D);
        Assert.Equal(15.3D, fromMargin["Fourth"] - fromMargin["Third"], 1);
    }

    // Excel prints a wide and a narrow area of a sheet, and their headers, at the scale the wide one needs to fit. That was
    // measured for areas that are too wide; areas that are too high follow the same rule.
    [Theory]
    [InlineData("A1:X20,A1:L20", 0U)]
    [InlineData("A1:L20,A1:X20", 1U)]
    [InlineData("A1:B20,A1:B120", 1U)]
    public void SaveAsPdf_ExcelWorkbook_PrintsAllAreasOfASheetAtOneScale(string areas, uint pagesHigh) {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Areas" });
        ExcelSheet sheet = document.Sheets[0];
        for (int column = 1; column <= 24; column++) sheet.Cell(1, column).Value("C" + column);
        sheet.Cell(120, 1).Value("End");
        sheet.PageSetup.PrintArea = areas;
        sheet.PageSetup.FitToWidth = 1;
        sheet.PageSetup.FitToHeight = pagesHigh;
        sheet.PageSetup.Header.Left.Text = "Side";

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        double[] sizes = pdf.GetPages().SelectMany(page => page.GetWords().Where(word => word.Text is "Side" or "C1")).Select(word => word.Letters[0].PointSize).ToArray();
        Assert.Equal(4, sizes.Length);
        Assert.InRange(sizes[0], 3D, 8D);
        Assert.All(sizes, size => Assert.Equal(sizes[0], size, 1));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Worksheet_First_And_Even_HeaderFooter_Text_Zones() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterVariants.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Ledger" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Entry");
            sheet.Cell(1, 2).Value("Amount");
            for (int row = 2; row <= 90; row++) {
                sheet.Cell(row, 1).Value("Ledger row " + row.ToString(CultureInfo.InvariantCulture));
                sheet.Cell(row, 2).Value(row * 10);
            }

            sheet.PageSetup.Header.Center.Text = "Odd Header &A";
            sheet.PageSetup.Footer.Center.Text = "Odd Footer &P";
            sheet.PageSetup.FirstPageHeader.Center.Text = "First Header &A";
            sheet.PageSetup.FirstPageFooter.Center.Text = "First Footer &P";
            sheet.PageSetup.EvenPageHeader.Center.Text = "Even Header &A";
            sheet.PageSetup.EvenPageFooter.Center.Text = "Even Footer &P";

            ExcelSheet.ExcelHeaderFooterInfo snapshot = sheet.GetHeaderFooter();
            Assert.True(snapshot.DifferentFirstPage);
            Assert.True(snapshot.DifferentOddAndEvenPages);
            Assert.Equal("Odd Header &A", snapshot.HeaderCenter);
            Assert.Equal("First Header &A", snapshot.FirstHeaderCenter);
            Assert.Equal("Even Header &A", snapshot.EvenHeaderCenter);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(48))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.True(pdf.NumberOfPages >= 3);
        string firstPage = pdf.GetPage(1).Text;
        string secondPage = pdf.GetPage(2).Text;
        string thirdPage = pdf.GetPage(3).Text;
        Assert.Contains("First Header Ledger", firstPage);
        Assert.Contains("First Footer 1", firstPage);
        Assert.Contains("Even Header Ledger", secondPage);
        Assert.Contains("Even Footer 2", secondPage);
        Assert.Contains("Odd Header Ledger", thirdPage);
        Assert.Contains("Odd Footer 3", thirdPage);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_Blank_First_And_Even_HeaderFooter_Variants() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfBlankHeaderFooterVariants.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Ledger" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Entry");
            for (int row = 2; row <= 90; row++) {
                sheet.Cell(row, 1).Value("Ledger row " + row.ToString(CultureInfo.InvariantCulture));
            }

            sheet.PageSetup.Header.Center.Text = "Odd Header &A";
            sheet.PageSetup.Footer.Center.Text = "Odd Footer &P";
            sheet.PageSetup.DifferentFirstPage = true;
            sheet.PageSetup.FirstPageHeader.Center.Text = string.Empty;
            sheet.PageSetup.FirstPageFooter.Center.Text = string.Empty;
            sheet.PageSetup.DifferentOddAndEvenPages = true;
            sheet.PageSetup.EvenPageHeader.Center.Text = string.Empty;
            sheet.PageSetup.EvenPageFooter.Center.Text = string.Empty;
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(48))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.True(pdf.NumberOfPages >= 3);
        string firstPage = pdf.GetPage(1).Text;
        string secondPage = pdf.GetPage(2).Text;
        string thirdPage = pdf.GetPage(3).Text;
        Assert.DoesNotContain("Odd Header Ledger", firstPage);
        Assert.DoesNotContain("Odd Footer 1", firstPage);
        Assert.DoesNotContain("Odd Header Ledger", secondPage);
        Assert.DoesNotContain("Odd Footer 2", secondPage);
        Assert.Contains("Odd Header Ledger", thirdPage);
        Assert.Contains("Odd Footer 3", thirdPage);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Worksheet_HeaderFooter_Images() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterImages.xlsx");

        byte[] imageBytes = CreateMinimalRgbPng();
        byte[] bytes;
        byte[] disabledBytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Dashboard" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Metric");
            sheet.Cell(2, 1).Value("HeaderFooterImageBody");
            sheet.PageSetup.Header.Center.Text = "Logo Header";
            sheet.PageSetup.Header.Center.Image(imageBytes, width: OfficeLength.Points(24), height: OfficeLength.Points(16));

            ExcelSheet.ExcelHeaderFooterInfo snapshot = sheet.GetHeaderFooter();
            Assert.True(snapshot.HeaderHasPicturePlaceholder);
            Assert.NotNull(snapshot.HeaderCenterImage);
            Assert.Equal(ExcelHeaderFooterPosition.Center, snapshot.HeaderCenterImage!.Position);
            Assert.Equal("image/png", snapshot.HeaderCenterImage.ContentType);
            Assert.Equal(24, snapshot.HeaderCenterImage.Width.ToPoints());
            Assert.Equal(16, snapshot.HeaderCenterImage.Height.ToPoints());
            Assert.Equal(imageBytes, snapshot.HeaderCenterImage.Bytes);

            document.Save();

            var options = new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54))
            };
            bytes = document.ToPdf(options).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

            disabledBytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(320)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(54)),
                WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~ExcelPdfWorksheetFeatures.HeaderFooterImages
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Logo Header", text);
        Assert.Contains("HeaderFooterImageBody", text);

        var extractedImages = PdfCore.PdfImageExtractor.ExtractImages(bytes);
        var extractedImage = Assert.Single(extractedImages);
        Assert.Equal(1, extractedImage.PageNumber);
        Assert.Equal("png", extractedImage.FileExtension);
        Assert.Equal("image/png", extractedImage.ContentType);
        Assert.True(extractedImage.IsImageFile);

        Assert.Empty(PdfCore.PdfImageExtractor.ExtractImages(disabledBytes));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Routes_HeaderFooter_Images_To_First_And_Even_Variants() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHeaderFooterVariantImages.xlsx");

        byte[] imageBytes = CreateMinimalRgbPng();
        byte[] bytes;
        using (ExcelDocument source = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Ledger" })) {
            ExcelSheet sourceSheet = source.Sheets[0];
            sourceSheet.Cell(1, 1).Value("Entry");
            for (int row = 2; row <= 90; row++) {
                sourceSheet.Cell(row, 1).Value("Ledger row " + row.ToString(CultureInfo.InvariantCulture));
            }

            sourceSheet.PageSetup.Header.Center.Text = "Odd Header &A";
            sourceSheet.PageSetup.Footer.Center.Text = "Odd Footer &P";
            sourceSheet.PageSetup.Header.Center.Image(imageBytes, width: OfficeLength.Points(24), height: OfficeLength.Points(16));

            using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(source, package => {
                Worksheet worksheet = package.WorkbookPart!.WorksheetParts.Single().Worksheet;
                HeaderFooter headerFooter = worksheet.GetFirstChild<HeaderFooter>()!;
                headerFooter.DifferentFirst = true;
                headerFooter.DifferentOddEven = true;
                headerFooter.OddHeader = new OddHeader("&COdd Header &A");
                headerFooter.FirstHeader = new FirstHeader("&C&GFirst Header &A");
                headerFooter.EvenHeader = new EvenHeader("&C&GEven Header &A");
                worksheet.Save();
            });
            ExcelSheet sheet = document.Sheets[0];

            ExcelSheet.ExcelHeaderFooterInfo snapshot = sheet.GetHeaderFooter();
            Assert.Equal("Odd Header &A", snapshot.HeaderCenter);
            Assert.Equal("&GFirst Header &A", snapshot.FirstHeaderCenter);
            Assert.Equal("&GEven Header &A", snapshot.EvenHeaderCenter);

            document.Save(workbookPath);

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(48))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        Assert.True(pdf.NumberOfPages >= 3);
        Assert.Contains("First Header Ledger", pdf.GetPage(1).Text);
        Assert.Contains("Even Header Ledger", pdf.GetPage(2).Text);
        Assert.Contains("Odd Header Ledger", pdf.GetPage(3).Text);

        int[] imagePages = PdfCore.PdfImageExtractor
            .ExtractImages(bytes)
            .Select(image => image.PageNumber)
            .Distinct()
            .OrderBy(page => page)
            .ToArray();
        Assert.Contains(1, imagePages);
        Assert.Contains(2, imagePages);
        Assert.DoesNotContain(3, imagePages);
        Assert.All(imagePages, page => Assert.True(page == 1 || page % 2 == 0, "Expected header image only on first and even pages."));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Can_Disable_Worksheet_HeaderFooter_Text_Zones() {
        string workbookPath = Path.Combine(_directoryWithFiles, "Zażółć-HeaderFooterDisabled.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Dashboard" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Metric");
            sheet.Cell(2, 1).Value("BodyOnly");
            sheet.PageSetup.Header.Center.Text = "DoNotExportHeader &F";
            sheet.PageSetup.Footer.Center.Text = "DoNotExportFooter";
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                WorksheetFeatures = ExcelPdfWorksheetFeatures.All & ~(ExcelPdfWorksheetFeatures.HeadersAndFooters | ExcelPdfWorksheetFeatures.CellStyles)
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("BodyOnly", text);
        Assert.DoesNotContain("DoNotExportHeader", text);
        Assert.DoesNotContain("DoNotExportFooter", text);
        Assert.DoesNotContain(Path.GetFileName(workbookPath), text);
        // The body text may embed its own font; the disabled zones must not pull in a Unicode fallback face.
        string raw = PdfOperatorSearchText.From(bytes);
        Assert.True(System.Text.RegularExpressions.Regex.Matches(raw, "/FontFile").Count <= 1);
    }

}
