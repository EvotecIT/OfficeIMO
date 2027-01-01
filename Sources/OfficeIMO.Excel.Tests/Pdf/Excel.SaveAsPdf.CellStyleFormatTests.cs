using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.TestAssets;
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
    public void SaveAsPdf_ExcelWorkbook_Maps_Basic_Cell_Font_And_Fill_Styles() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfCellStyles.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Styled" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1)
                .Value("StyledCell")
                .FontFamily("Consolas")
                .Bold()
                .Italic()
                .Underline()
                .Color(global::OfficeIMO.OfficeColor.Parse("112233"))
                .FillColor(global::OfficeIMO.OfficeColor.Parse("DDEEFF"));
            sheet.Cell(1, 2).Value("PlainCell");

            ExcelCellStyleInfo style = sheet.Cell(1, 1).GetStyle();
            Assert.True(style.Bold);
            Assert.True(style.Italic);
            Assert.True(style.Underline);
            Assert.Equal("Consolas", style.FontFamily);
            Assert.Equal("112233", style.FontColorHex);
            Assert.Equal("DDEEFF", style.FillColorHex);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("StyledCell", text);
        Assert.Contains("PlainCell", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Courier", "Consolas", "LiberationMono", "DejaVuSansMono");
        Assert.Contains("0.067 0.133 0.2 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.867 0.933 1 rg", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_ReportsAccountingUnderlineApproximationOncePerSheet() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Accounting");
        sheet.Cell(1, 1).Value("Single").UnderlineStyle(OfficeTextDecorationStyle.SingleAccounting);
        sheet.Cell(2, 1).Value("Double").UnderlineStyle(OfficeTextDecorationStyle.DoubleAccounting);

        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
            IncludeSheetHeadings = false,
            HeaderRowCount = 0
        });
        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings,
            item => item.Code == "accounting-underline-approximation");

        Assert.Equal("Accounting", warning.Source);
        Assert.Contains("2 accounting underline cell(s)", warning.Message, StringComparison.Ordinal);
        Assert.Contains("cell-width accounting line", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_PreservesCellFontsWhenDefaultFontChangesAcrossPlatforms() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHelveticaCellWithTimesDefault.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Fonts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("ArialCell").FontFamily("Arial");
            sheet.Cell(1, 2).Value("PlainCell");
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24)),
                PdfOptions = { FontFamily = "Times New Roman" }
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("ArialCell", text);
        Assert.Contains("PlainCell", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Helvetica", "Arial", "Calibri", "LiberationSans", "Liberation Sans");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_PreservesDistinctSerifCellFontsWithoutSlotCollisions() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfSameFamilyFontSlot.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Fonts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("FirstSerif").FontFamily("Times New Roman");
            sheet.Cell(1, 2).Value("SecondSerif").FontFamily("Georgia");
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                PdfOptions = CreateNamedGeorgiaPdfOptions(),
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("FirstSerif", text);
        Assert.Contains("SecondSerif", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Times", "LiberationSerif");
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Georgia");
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Reports_Unavailable_Cell_Font_Substitution() {
        const string unavailableFamily = "OfficeIMO Missing Font 7F0C9D";
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfUnavailableCellFont.xlsx");
        PdfCore.PdfDocumentConversionResult result;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Fonts" })) {
            document.Sheets[0]
                .Cell(1, 1)
                .Value("Unavailable font marker")
                .FontFamily(unavailableFamily);
            document.Save();

            result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreateTrustedHost() }
            });
        }

        PdfCore.PdfConversionWarning warning = Assert.Single(
            result.Warnings,
            item => item.Code == "font-family-substitution" && item.Details["fontFamily"] == unavailableFamily);
        Assert.Equal("Fonts", warning.Source);
        Assert.Equal("FontUnavailable", warning.Details["substitutionReason"]);
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Reports_Explicit_Font_Substitution_When_Host_Fonts_Are_Disabled() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfPortableCellFont.xlsx");
        PdfCore.PdfDocumentConversionResult result;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Fonts" })) {
            document.Sheets[0]
                .Cell(1, 1)
                .Value("Portable font marker")
                .FontFamily("Arial");
            document.Save();

            result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
            });
        }

        PdfCore.PdfConversionWarning warning = Assert.Single(
            result.Warnings,
            item => item.Code == "font-family-substitution");
        Assert.Equal("Arial", warning.Details["fontFamily"]);
        Assert.Equal("Helvetica", warning.Details["fallbackSlot"]);
        Assert.Equal("ResourcePolicy", warning.Details["substitutionReason"]);
        Assert.DoesNotContain("unavailable", warning.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_ReportsConfiguredSubstitutionForInheritedWorksheetFont() {
        const string targetFamily = "OfficeIMO Portable Worksheet";
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfInheritedFontSubstitution.xlsx");

        PdfCore.PdfDocumentConversionResult result;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Fonts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("AB");
            document.Save();

            ExcelCellStyleInfo inheritedStyle = sheet.Cell(1, 1).GetStyle();
            Assert.False(inheritedStyle.IsFontFamilyExplicit);
            string sourceFamily = Assert.IsType<string>(inheritedStyle.FontFamily);

            var configured = new PdfCore.PdfCreateOptions();
            configured
                .RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(
                    targetFamily,
                    ManagedTextShapingTestAssets.CreateFont(' ', 'A', 'B')))
                .RegisterFontFamilySubstitution(
                    sourceFamily,
                    targetFamily,
                    PdfCore.PdfFontFamilySubstitutionImpact.LayoutSensitive);

            result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions {
                PdfOptions = configured,
                IncludeSheetHeadings = false,
                HeaderRowCount = 0
            });
            _ = result.ToBytes();

            PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item =>
                item.Code == "font-family-substitution" &&
                item.Details.TryGetValue("fontFamily", out string? family) &&
                family == sourceFamily);
            Assert.Equal(OfficeDiagnosticSeverity.Warning, warning.Severity);
            Assert.Equal(targetFamily, warning.Details["resolvedFontFamily"]);
            Assert.Equal(bool.TrueString, warning.Details["plannedSubstitution"]);
            Assert.False(warning.Details.ContainsKey("fallbackSlot"));
        }
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_PreservesNamedCellFontWithConfiguredDefault() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfDefaultFontSlot.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Fonts" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("StyledSerif").FontFamily("Georgia");
            sheet.Cell(1, 2).Value("DefaultSerif");
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                PdfOptions = (CreateNamedGeorgiaPdfOptions()).With(configured => { configured.FontFamily = "Times New Roman"; }),
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("StyledSerif", text);
        Assert.Contains("DefaultSerif", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        AssertRawPdfContainsAnyBaseFont(rawPdf, "Georgia");
    }

    private static PdfCore.PdfCreateOptions CreateNamedGeorgiaPdfOptions() =>
        new PdfCore.PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfCore.PdfEmbeddedFontFamily(
                "Georgia",
                OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont()));

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Conditional_ColorScale_Fills() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfConditionalColorScale.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Conditional" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Score");
            sheet.Cell(2, 1).Value(0);
            sheet.Cell(3, 1).Value(50);
            sheet.Cell(4, 1).Value(100);
            sheet.Range("A2:A4").ConditionalFormat().ColorScale(global::OfficeIMO.OfficeColor.FromRgba(0xFF, 0x00, 0x00, 0xFF), global::OfficeIMO.OfficeColor.FromRgba(0x00, 0xFF, 0x00, 0xFF));

            ExcelConditionalFormat rule = Assert.Single(sheet.GetConditionalFormattingRules("A2:A4"));
            Assert.Equal(ExcelConditionalFormatType.ColorScale, rule.Type);
            Assert.Equal(new OfficeColor?[] { OfficeColor.Parse("#FF0000"), OfficeColor.Parse("#00FF00") }, rule.ColorScaleColors);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Score", text);
        Assert.Contains("100", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("1 0 0 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.502 0.502 0 rg", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0 1 0 rg", rawPdf, StringComparison.Ordinal);
    }

    private static void AssertRawPdfContainsAnyBaseFont(string rawPdf, params string[] fontNameParts) {
        string[] baseFonts = Regex.Matches(rawPdf, @"/BaseFont /([^\s/<>\[\]()]+)")
            .Cast<Match>()
            .Select(match => match.Groups[1].Value)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        Assert.True(
            // Embedded subsets carry a six-letter tag (ABCDEF+) before the font name.
            fontNameParts.Any(fontNamePart => Regex.IsMatch(rawPdf, "/BaseFont /(?:[A-Z]{6}\\+)?" + Regex.Escape(fontNamePart),
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)),
            "Expected raw PDF to contain one of these BaseFont names: " + string.Join(", ", fontNameParts) + ". Actual BaseFont names: " + string.Join(", ", baseFonts));
    }

    [Fact]
    public void SaveAsPdf_ConditionalRulesChangeTheFontAndReportWhatIsLost() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Rules");
        for (int row = 1; row <= 3; row++) sheet.Cell(row, 1).Value(row);
        sheet.Cell(1, 2).Value(4);
        sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
            Range = "A1 A3", Type = ExcelConditionalFormatType.CellIs, Operator = ExcelConditionalFormattingOperator.GreaterThan, Formulas = new[] { "1" },
            DifferentialFontColor = OfficeColor.Red, DifferentialFontBold = true
        });
        sheet.Range("B1").ConditionalFormat().Formula("MOD(B1,2)=0", fillColor: OfficeColor.Blue);
        // No cell of this rule holds anything, so nothing is lost.
        sheet.Range("B2:B3").ConditionalFormat().Formula("B2>5", fillColor: OfficeColor.Blue);
        // Excel fills these empty cells: one counts as zero, and the other rule, which cannot be evaluated, always holds.
        sheet.Range("B2").ConditionalFormat().Formula("B2<5", fillColor: OfficeColor.Lime);
        sheet.Range("B3").ConditionalFormat().Formula("TRUE", fillColor: OfficeColor.Blue);
        // A formula without a saved result is not empty, and the known value beside it does not hide that.
        sheet.Cell(1, 4).Formula("5+5");
        sheet.Cell(2, 4).Value(7);
        sheet.Range("C1:C2").ConditionalFormat().Formula("D1<5", fillColor: OfficeColor.Lime);

        var options = new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0 };
        PdfCore.PdfDocumentConversionResult result = document.ConvertToPdfWithEvidence(options);

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(result.Value.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        var red = Assert.Single(pdf.GetPage(1).Letters, letter => letter.Color.ToRGBValues() is (1d, 0d, 0d));
        Assert.Equal("3", red.Value);
        Assert.Contains("Bold", red.FontName);
        Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() is (0d, 1d, 0d));
        string[] lost = result.Warnings.Where(warning => warning.Code.Contains("CONDITIONAL", StringComparison.OrdinalIgnoreCase)).Select(warning => warning.Message).ToArray();
        Assert.Equal(new[] { "Rules!B1.", "Rules!B3.", "Rules!C1:C2." }, lost.Select(message => message.Substring(message.LastIndexOf(' ') + 1)).OrderBy(place => place, StringComparer.Ordinal));
    }

    [Fact]
    public void SaveAsPdf_FillsWithTheFirstRuleThatSetsOneAlsoAboveColorScales() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Rules");
        for (int column = 1; column <= 3; column++) {
            sheet.Cell(1, column).Value(1);
            sheet.Cell(2, column).Value(2);
        }
        sheet.Range("A1:A2").ConditionalFormat().Formula("A1>1", fillColor: OfficeColor.Blue);
        sheet.Range("A1:A2").ConditionalFormat().ColorScale(OfficeColor.Red, OfficeColor.Lime);
        sheet.Range("B1:B2").ConditionalFormat().ColorScale(OfficeColor.Yellow, OfficeColor.Cyan);
        sheet.Range("B1:B2").ConditionalFormat().Formula("B1>1", fillColor: OfficeColor.Black);

        // The first rule cannot be evaluated, so the second one is not known to come before the scale.
        sheet.Range("C1:C2").ConditionalFormat().Formula("MOD(C1,2)=0", fillColor: OfficeColor.Black);
        sheet.Range("C1:C2").ConditionalFormat().Formula("C1>1", fillColor: OfficeColor.Black);
        sheet.Range("C1:C2").ConditionalFormat().ColorScale(OfficeColor.Yellow, OfficeColor.Magenta);

        string content = Encoding.ASCII.GetString(document.ToPdf(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0, PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false } }).ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.All(new[] { "1 0 0 rg", "0 0 1 rg", "1 1 0 rg", "0 1 1 rg", "1 0 1 rg" }, fill => Assert.Contains(fill, content));
        Assert.DoesNotContain("0 1 0 rg", content);
    }

    [Fact]
    public void SaveAsPdf_CellValueRulesReadTextAsGreaterThanNumbersAndEmptyCellsAsZero() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Rules");
        sheet.Cell(1, 1).Value("Score");
        sheet.Cell(3, 1).Value(50);
        foreach ((ExcelConditionalFormattingOperator comparison, OfficeColor color) in new[] { (ExcelConditionalFormattingOperator.GreaterThan, OfficeColor.Red), (ExcelConditionalFormattingOperator.LessThan, OfficeColor.Blue) })
            sheet.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "A1:A3", Type = ExcelConditionalFormatType.CellIs, Operator = comparison, Formulas = new[] { "50" }, DifferentialFillColor = color });

        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0 });

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(result.Value.ToBytes()));
        double Top((double, double, double) color) => Assert.Single(pdf.GetPage(1).Paths, path => path.IsFilled && path.FillColor!.ToRGBValues() == color).GetBoundingRectangle()!.Value.Top;
        Assert.True(Top((1d, 0d, 0d)) > Top((0d, 0d, 1d)));
        Assert.DoesNotContain(result.Warnings, warning => warning.Code.Contains("CONDITIONAL", StringComparison.OrdinalIgnoreCase));
    }

    [Theory]
    [InlineData("t=\"str\"><v>1</v>", true)]
    [InlineData("t=\"str\"><f>LEFT(1)</f><v>1</v>", true)]
    [InlineData("t=\"str\"><f>LEFT(1)</f><v>#tag</v>", true)]
    [InlineData("t=\"b\"><v>1</v>", true)]
    [InlineData("t=\"d\"><v>2026-01-01</v>", false)]
    [InlineData("t=\"e\"><f>1/0</f><v>#DIV/0!</v>", false)]
    [InlineData("><f>5+5</f><v>10</v>", false)]
    [InlineData("><f>5+5</f>", null)]
    public void ConditionalComparisonsReadTheStoredTypeOfAValue(string cell, bool? greater) {
        using var package = new MemoryStream();
        using (ExcelDocument created = ExcelDocument.Create()) {
            ExcelSheet source = created.AddSheet("Rules");
            source.Cell(1, 1).Value(1);
            source.AddConditionalFormattingRule(new ExcelConditionalFormat { Range = "A1", Type = ExcelConditionalFormatType.CellIs, Operator = ExcelConditionalFormattingOperator.GreaterThan, Formulas = new[] { "50000" }, DifferentialFillColor = OfficeColor.Red });
            source.Range("B1").ConditionalFormat().Formula("A1>50000", fillColor: OfficeColor.Red);
            created.Save(package);
        }
        using (var archive = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            using Stream part = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            string xml = new StreamReader(part).ReadToEnd();
            byte[] edited = Encoding.UTF8.GetBytes(Regex.Replace(xml, "<(x:)?c r=\"A1\".*?</(x:)?c>", match => "<c xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" r=\"A1\" " + cell + "</c>"));
            part.SetLength(0);
            part.Write(edited, 0, edited.Length);
        }
        package.Position = 0;
        using ExcelDocument document = ExcelDocument.Load(package);
        ExcelSheet sheet = document.Sheets[0];
        var diagnostics = new List<OfficeDiagnostic>();

        IReadOnlyList<ExcelConditionalCellFormat?>? formats = ExcelConditionalVisualEvaluator.EvaluateFormats(sheet, new ExcelConditionalCells(new[] { 1, 1 }, new[] { 1, 2 }, _ => string.Empty), "A1:B1", new DateTime(2026, 1, 1), diagnostics);

        Assert.All(formats!, format => Assert.Equal(greater == true, format != null));
        Assert.Equal(greater == null ? 2 : 0, diagnostics.Count);
    }

    [Fact]
    public void SaveAsPdf_AppliesConditionalRulesToLongLists() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("List");
        for (int row = 1; row <= 12_600; row++) sheet.Cell(row, 8).Value(row);
        sheet.Range("H1:H12600").ConditionalFormat().TopBottom(1, fillColor: OfficeColor.Red);
        sheet.Range("A1:H12600").ConditionalFormat().Formula("$H1<3", fillColor: OfficeColor.Blue);

        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0, PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false } });
        string content = Encoding.ASCII.GetString(result.Value.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.Single(Regex.Matches(content, "1 0 0 rg"));
        Assert.Contains("0 0 1 rg", content);
        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.Code == ExcelImageExportDiagnosticCodes.ConditionalReferenceLimitExceeded);
    }

    [Fact]
    public void SaveAsPdf_ConditionalRulesReadTheSheetThatTheyName() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Rules");
        ExcelSheet limits = document.AddSheet("My limits");
        sheet.Cell(1, 1).Value(1);
        sheet.Cell(1, 2).Value(1);
        limits.Cell(1, 1).Value(9);
        sheet.Range("A1").ConditionalFormat().Formula("'My limits'!A1>5", fillColor: OfficeColor.Red);
        sheet.Range("B1").ConditionalFormat().Formula("Missing!A1<5", fillColor: OfficeColor.Blue);

        var result = document.ConvertToPdfWithEvidence(new ExcelPdfExportOptions { IncludeSheetHeadings = false, HeaderRowCount = 0, PdfOptions = new PdfCore.PdfCreateOptions { CompressContentStreams = false } });
        string content = Encoding.ASCII.GetString(result.Value.ToBytes(new PdfCore.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.Contains("1 0 0 rg", content);
        Assert.DoesNotContain("0 0 1 rg", content);
        Assert.Contains("Rules!B1", Assert.Single(result.Warnings, warning => warning.Code.Contains("CONDITIONAL", StringComparison.OrdinalIgnoreCase)).Message);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Conditional_DataBar_Overlays() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfConditionalDataBar.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Conditional" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Score");
            sheet.Cell(2, 1).Value(0);
            sheet.Cell(3, 1).Value(50);
            sheet.Cell(4, 1).Value(100);
            sheet.Range("A2:A4").ConditionalFormat().DataBar(global::OfficeIMO.OfficeColor.FromRgba(0x5B, 0x9B, 0xD5, 0xFF));

            ExcelConditionalFormat rule = Assert.Single(sheet.GetConditionalFormattingRules("A2:A4"));
            Assert.Equal(ExcelConditionalFormatType.DataBar, rule.Type);
            Assert.Equal(OfficeColor.Parse("#5B9BD5"), rule.DataBarColor);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Score", text);
        Assert.Contains("100", text);

        string rawPdf = PdfOperatorSearchText.From(bytes);
        // Each bar is a rectangle that its fade is clipped to. The lowest value has a tenth of the cell and the highest nine.
        double[] widths = Regex.Matches(rawPdf, DataBarPattern).Cast<Match>()
            .Select(bar => double.Parse(bar.Groups["width"].Value, CultureInfo.InvariantCulture)).ToArray();
        Assert.Equal(3, widths.Length);
        Assert.Equal(9D, widths.Max() / widths.Min(), 1);
    }

    private const string DataBarPattern = @"(?<x>-?\d+(?:\.\d+)?) (?<y>-?\d+(?:\.\d+)?) (?<width>-?\d+(?:\.\d+)?) (?<height>-?\d+(?:\.\d+)?) re\s+W\s+n\s+/\S+ sh";

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Preserves_Negative_Conditional_DataBars() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfConditionalNegativeDataBar.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Conditional" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Delta");
            sheet.Cell(2, 1).Value(-100);
            sheet.Cell(3, 1).Value(0);
            sheet.Cell(4, 1).Value(100);
            sheet.Range("A2:A4").ConditionalFormat().DataBar(global::OfficeIMO.OfficeColor.FromRgba(0x5B, 0x9B, 0xD5, 0xFF));
            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        string rawPdf = PdfOperatorSearchText.From(bytes);
        MatchCollection barRects = Regex.Matches(rawPdf, DataBarPattern);

        // A rule without the extension of Excel 2010 has no axis: every bar starts at the left and the least value has the shortest one.
        var bars = barRects.Cast<Match>().Select(bar => (X: double.Parse(bar.Groups["x"].Value, CultureInfo.InvariantCulture), Width: double.Parse(bar.Groups["width"].Value, CultureInfo.InvariantCulture))).ToArray();
        Assert.Equal(3, bars.Length);
        Assert.All(bars, bar => Assert.Equal(bars[0].X, bar.X, 1));
        Assert.Equal(new[] { 1D, 5D, 9D }, bars.Select(bar => Math.Round(bar.Width / bars[0].Width, 1)));
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Conditional_IconSet_Indicators() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfConditionalIconSet.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Conditional" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Score");
            sheet.Cell(2, 1).Value(0);
            sheet.Cell(3, 1).Value(50);
            sheet.Cell(4, 1).Value(100);
            sheet.Range("A2:A4").ConditionalFormat().IconSet(ExcelIconSet.ThreeTrafficLights1, showValue: true, reverseIconOrder: false);

            ExcelConditionalFormat rule = Assert.Single(sheet.GetConditionalFormattingRules("A2:A4"));
            Assert.Equal(ExcelConditionalFormatType.IconSet, rule.Type);
            Assert.Equal(ExcelIconSet.ThreeTrafficLights1, rule.IconSet);
            Assert.True(rule.IconSetShowValue);
            Assert.False(rule.IconSetReverse);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(240)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Score", text);
        Assert.Contains("100", text);

        var expected = new[] { OfficeColor.FromRgb(214, 85, 50), OfficeColor.FromRgb(234, 194, 130), OfficeColor.FromRgb(104, 164, 144) };
        var primitives = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(bytes)).Pages[0].GetIdentityVisualPrimitives();
        var lights = primitives.Where(item => item.FillColor is OfficeColor color &&
            expected.Any(target => color.R == target.R && color.G == target.G && color.B == target.B)).OrderBy(item => item.Y).ToArray();
        Assert.Equal(3, lights.Length);
        for (int index = 0; index < lights.Length; index++) {
            OfficeColor actual = lights[index].FillColor!.Value;
            Assert.Equal(expected[index], actual);
            Assert.InRange(Math.Abs(lights[index].Width - lights[index].Height), 0D, 0.01D);
            Assert.InRange(lights[index].Width, 10.4D, 10.6D);
        }
    }


    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Cell_Alignment_And_Borders() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfCellAlignmentBorders.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "StyleLayout" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Label");
            sheet.Cell(1, 2).Value("ZZ");
            sheet.Cell(2, 1).Value("Reference");
            sheet.Cell(2, 2).Value("LeftInColumn");
            sheet.Cell(1, 2).HorizontalAlignment(ExcelHorizontalAlignment.Right);
            sheet.Cell(1, 2).VerticalAlignment(ExcelVerticalAlignment.Bottom);
            sheet.Cell(1, 2).Border(ExcelBorderStyle.Medium, global::OfficeIMO.OfficeColor.Parse("445566"));

            ExcelCellStyleInfo style = sheet.Cell(1, 2).GetStyle();
            Assert.Equal("right", style.HorizontalAlignmentToken);
            Assert.Equal("bottom", style.VerticalAlignmentToken);
            Assert.NotNull(style.Border);
            Assert.Equal("medium", style.Border!.Left!.Style);
            Assert.Equal("FF445566", style.Border.Left.ColorArgb);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        var page = pdf.GetPage(1);
        string text = page.Text;
        Assert.Contains("ZZ", text);
        Assert.Contains("LeftInColumn", text);

        double rightAlignedX = FindWordStartX(page, "ZZ");
        double sameColumnLeftX = FindWordStartX(page, "LeftInColumn");
        Assert.True(rightAlignedX > sameColumnLeftX + 20D, $"Expected right-aligned cell text to move toward the authored worksheet column's right edge. Right x: {rightAlignedX:0.##}, left-reference x: {sameColumnLeftX:0.##}.");

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.267 0.333 0.4 RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains("1.25 w", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Dashed_Cell_Border_Styles() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfCellBorderDashStyles.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "BorderStyles" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Dashed");
            sheet.Cell(1, 2).Value("Dotted");
            sheet.Cell(1, 3).Value("DashDot");
            sheet.Cell(1, 1).Border(ExcelBorderStyle.Dashed, global::OfficeIMO.OfficeColor.Parse("123456"));
            sheet.Cell(1, 2).Border(ExcelBorderStyle.Dotted, global::OfficeIMO.OfficeColor.Parse("654321"));
            sheet.Cell(1, 3).Border(ExcelBorderStyle.MediumDashDot, global::OfficeIMO.OfficeColor.Parse("445566"));

            Assert.Equal("dashed", sheet.Cell(1, 1).GetStyle().Border!.Left!.Style);
            Assert.Equal("dotted", sheet.Cell(1, 2).GetStyle().Border!.Left!.Style);
            Assert.Equal("mediumdashdot", sheet.Cell(1, 3).GetStyle().Border!.Left!.Style);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using (PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes))) {
            string text = pdf.GetPage(1).Text;
            Assert.Contains("Dashed", text);
            Assert.Contains("Dotted", text);
            Assert.Contains("DashDot", text);
        }

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("[1.5 0.75] 0 d", rawPdf, StringComparison.Ordinal);
        Assert.Contains("[0.5 0.75] 0 d", rawPdf, StringComparison.Ordinal);
        Assert.Contains("[3.75 1.875 1.25 1.875] 0 d", rawPdf, StringComparison.Ordinal);
        Assert.Contains("1 J", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Double_And_Diagonal_Cell_Borders() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfCellBorderDoubleDiagonal.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "BorderStyles" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Double");
            sheet.Cell(1, 2).Value("Diagonal");
            sheet.Cell(1, 1).Border(ExcelBorderStyle.Double, global::OfficeIMO.OfficeColor.Parse("123456"));
            sheet.Cell(1, 2).DiagonalBorder(ExcelBorderStyle.Double, global::OfficeIMO.OfficeColor.Parse("654321"), diagonalUp: true, diagonalDown: true);

            ExcelCellStyleInfo doubleStyle = sheet.Cell(1, 1).GetStyle();
            Assert.Equal("double", doubleStyle.Border!.Top!.Style);
            ExcelCellStyleInfo diagonalStyle = sheet.Cell(1, 2).GetStyle();
            Assert.True(diagonalStyle.Border!.DiagonalUp);
            Assert.True(diagonalStyle.Border.DiagonalDown);
            Assert.Equal("double", diagonalStyle.Border.Diagonal!.Style);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 0,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        string rawPdf = PdfOperatorSearchText.From(bytes);
        Assert.Contains("0.071 0.204 0.337 RG", rawPdf, StringComparison.Ordinal);
        Assert.Contains("0.396 0.263 0.129 RG", rawPdf, StringComparison.Ordinal);
        Assert.True(rawPdf.Split(new[] { " S" }, StringSplitOptions.None).Length - 1 >= 10, "Expected Excel double and diagonal borders to emit multiple stroked lines.");
        Assert.True(rawPdf.Contains(" m ", StringComparison.Ordinal) && rawPdf.Contains(" l S", StringComparison.Ordinal), "Expected Excel diagonal borders to emit PDF line segments.");

        using (PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes))) {
            string text = pdf.GetPage(1).Text;
            Assert.Contains("Double", text);
            Assert.Contains("Diagonal", text);
        }
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Common_Number_Formats() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfNumberFormats.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Formats" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Kind");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Currency");
            sheet.Cell(2, 2).Value(1234.5).NumberFormat("\"$\"#,##0.00");
            sheet.Cell(3, 1).Value("Percent");
            sheet.Cell(3, 2).Value(0.257).NumberFormat("0.0%");
            sheet.Cell(4, 1).Value("Date");
            sheet.Cell(4, 2).Value(new DateTime(2026, 1, 15)).NumberFormat("yyyy-mm-dd");
            sheet.Cell(5, 1).Value("Minutes");
            sheet.Cell(5, 2).Value(new DateTime(2026, 1, 15, 0, 30, 5)).NumberFormat("mm:ss");
            sheet.Cell(6, 1).Value("Negative");
            sheet.Cell(6, 2).Value(-1234).NumberFormat("#,##0;(#,##0)");
            sheet.Cell(7, 1).Value("Zero");
            sheet.Cell(7, 2).Value(0).NumberFormat("#,##0;(#,##0);-");
            // Wide enough that Excel would show each value rather than "####".
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(24));

            ExcelCellStyleInfo currencyStyle = sheet.Cell(2, 2).GetStyle();
            Assert.Equal("\"$\"#,##0.00", currencyStyle.NumberFormatCode);
            ExcelCellStyleInfo percentStyle = sheet.Cell(3, 2).GetStyle();
            Assert.Equal("0.0%", percentStyle.NumberFormatCode);
            ExcelCellStyleInfo dateStyle = sheet.Cell(4, 2).GetStyle();
            Assert.Equal("yyyy-mm-dd", dateStyle.NumberFormatCode);
            Assert.True(dateStyle.IsDateLike);

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(360)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Concat(Enumerable.Range(1, pdf.NumberOfPages).Select(page => pdf.GetPage(page).Text));
        Assert.Contains("$1,234.50", text);
        Assert.Contains("25.7%", text);
        Assert.Contains("2026-01-15", text);
        Assert.Contains("30:05", text);
        Assert.Contains("(1,234)", text);
        Assert.Contains("Zero", text);
        Assert.Contains("-", text);
        Assert.DoesNotContain("01:05", text);
        Assert.DoesNotContain("1234.5", text);
        Assert.DoesNotContain("0.257", text);
        Assert.DoesNotContain("-1,234", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_NumberFormatSections_DoNotExpandAllSemicolonSegments() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfHostileNumberFormatSections.xlsx");
        string extraSections = string.Concat(Enumerable.Repeat(";[Red]0", 20000));

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Formats" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Kind");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("ManySections");
            sheet.Cell(2, 2).Value(1234).NumberFormat("#,##0" + extraSections);
            sheet.Cell(3, 1).Value("QuotedSectionSeparator");
            sheet.Cell(3, 2).Value(-12).NumberFormat("0;\"minus;literal\"0" + extraSections);
            sheet.ColumnWidth(2, ExcelColumnWidth.Characters(24));

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(420),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = string.Concat(Enumerable.Range(1, pdf.NumberOfPages).Select(page => pdf.GetPage(page).Text));
        Assert.Contains("ManySections", text);
        Assert.Contains("1,234", text);
        Assert.Contains("QuotedSectionSeparator", text);
        // A separate negative section formats the magnitude; the literal supplies any sign.
        Assert.Contains("minus;literal12", text);
    }

    [Fact]
    public void SaveAsPdf_ExcelWorkbook_Maps_Elapsed_Time_And_Quoted_Number_Literals() {
        string workbookPath = Path.Combine(_directoryWithFiles, "ExcelPdfElapsedAndQuotedFormats.xlsx");

        byte[] bytes;
        using (ExcelDocument document = ExcelDocument.Create(workbookPath, new ExcelCreateOptions { FirstSheetName = "Formats" })) {
            ExcelSheet sheet = document.Sheets[0];
            sheet.Cell(1, 1).Value("Kind");
            sheet.Cell(1, 2).Value("Value");
            sheet.Cell(2, 1).Value("Elapsed");
            sheet.Cell(2, 2).Value(1.5).NumberFormat("[h]:mm");
            sheet.Cell(3, 1).Value("Units");
            sheet.Cell(3, 2).Value(12).NumberFormat("0 \"kg\"");
            sheet.Cell(4, 1).Value("Elapsed units");
            sheet.Cell(4, 2).Value(1.5).NumberFormat("[h] \"hours\"");

            document.Save();

            bytes = document.ToPdf(new ExcelPdfExportOptions {
                IncludeSheetHeadings = false,
                HeaderRowCount = 1,
                PageSize = new global::OfficeIMO.OfficePageSize(OfficeIMO.OfficeLength.Points(360),OfficeIMO.OfficeLength.Points(220)),
                Margins = global::OfficeIMO.OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(24))
            }).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        }

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(bytes));
        string text = pdf.GetPage(1).Text;
        Assert.Contains("Elapsed", text);
        Assert.Contains("36:00", text);
        Assert.Contains("Units", text);
        Assert.Contains("12 kg", text);
        Assert.Contains("Elapsed units", text);
        Assert.Contains("36 hours", text);
        Assert.DoesNotContain("12:00", text);
        Assert.DoesNotContain("hour0", text);
        Assert.DoesNotContain("kg12", text);
    }
}
