using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using S = DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

[Collection(PdfAnalysisPerformanceCollection.Name)]
public class PdfTableStreamExportContracts {
    [Fact]
    public void WordTableExport_WritesToNonSeekableDestination() {
        using PdfDocument source = CreateSourceDocument();
        PdfDocumentReadResult logical = source.Read();
        using var destination = new NonSeekableWriteStream();

        source.SaveAsWord(destination, PdfWordExportOptions.CreateTablesOnly());

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(destination.ToArray()), false);
        Assert.NotNull(package.MainDocumentPart);
    }

    [Fact]
    public void PowerPointTableExport_WritesToNonSeekableDestination() {
        using PdfDocument source = CreateSourceDocument();
        PdfDocumentReadResult logical = source.Read();
        using var destination = new NonSeekableWriteStream();

        source.SaveAsPowerPoint(destination);

        using PresentationDocument package = PresentationDocument.Open(new MemoryStream(destination.ToArray()), false);
        Assert.NotNull(package.PresentationPart);
    }

    [Fact]
    public async Task TableConversions_ProvideReportsAndAsyncCallerOwnedStreamWrites() {
        using PdfDocument source = CreateSourceDocument();
        PdfDocumentReadResult logical = source.Read();

        PdfWordConversionResult wordResult = logical.ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        PdfExcelTableImportResult excelResult = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPointResult = logical.ConvertToPowerPointWithEvidence();

        using var wordDocument = wordResult.Value;
        using var excelDocument = excelResult.Value;
        Assert.ThrowsAny<OfficeConversionException>(() => wordResult.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => excelResult.ThrowIfLoss());
        Assert.ThrowsAny<OfficeConversionException>(() => powerPointResult.ThrowIfLoss());
        using var powerPointPresentation = powerPointResult.Value;
        Assert.NotEmpty(wordDocument.ToBytes());
        Assert.NotEmpty(excelDocument.ToBytes());
        Assert.NotEmpty(powerPointPresentation.ToBytes());
        Assert.True(wordResult.Report.HasLoss);
        Assert.Contains(wordResult.Report.Warnings, warning =>
            warning.Code == "pdf-text-content-not-imported" &&
            warning.LossKind == OfficeConversionLossKind.Omission);
        Assert.True(excelResult.Report.HasLoss);
        Assert.True(powerPointResult.Report.HasLoss);
        Assert.True(excelResult.HasOmittedPageContent);
        Assert.True(powerPointResult.HasOmittedPageContent);
        Assert.NotNull(powerPointResult.Report.SourceScope);
        Assert.Equal(1, excelResult.Report.SourceScope.NonTableTextBlockCount);
        Assert.Equal(1, powerPointResult.Report.SourceScope!.NonTableTextBlockCount);
        Assert.Equal(0, excelResult.Report.SourceScope.DetectedTableCount);
        Assert.Equal(0, powerPointResult.Report.SourceScope.DetectedTableCount);

        using var wordStream = new MemoryStream();
        using var excelStream = new MemoryStream();
        using var powerPointStream = new MemoryStream();
        await source.SaveAsWordAsync(wordStream, PdfWordExportOptions.CreateTablesOnly());
        await source.SaveAsExcelAsync(excelStream);
        await source.SaveAsPowerPointAsync(powerPointStream);

        wordStream.WriteByte(0);
        excelStream.WriteByte(0);
        powerPointStream.WriteByte(0);
        Assert.True(wordStream.Length > 1);
        Assert.True(excelStream.Length > 1);
        Assert.True(powerPointStream.Length > 1);
    }

    [Fact]
    public void WordEditableConversionPreservesMixedSourcePageSizes() {
        byte[] source = PdfDocument.Create().Compose(composer => {
            composer.Page(page => page
                .Size(global::OfficeIMO.OfficeLength.Points(420D), global::OfficeIMO.OfficeLength.Points(595D))
                .Margin(global::OfficeIMO.OfficeLength.Points(36D))
                .Content(content => content.Column(column =>
                    column.Item().Paragraph(paragraph => paragraph.AddText("Small invoice page")))));
            composer.Page(page => page
                .Size(global::OfficeIMO.OfficeLength.Points(612D), global::OfficeIMO.OfficeLength.Points(792D))
                .Margin(global::OfficeIMO.OfficeLength.Points(36D))
                .Content(content => content.Column(column =>
                    column.Item().Paragraph(paragraph => paragraph.AddText("Letter invoice page")))));
        }).ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        using OfficeIMO.Word.WordDocument word = (logical.ConvertToWordWithEvidence()).Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(word.ToBytes()), false);
        DocumentFormat.OpenXml.Wordprocessing.PageSize[] pageSizes = package.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.SectionProperties>()
            .Select(static section => section.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.PageSize>()!)
            .ToArray();

        Assert.Equal(2, pageSizes.Length);
        Assert.Equal(8400U, pageSizes[0].Width!.Value);
        Assert.Equal(11900U, pageSizes[0].Height!.Value);
        Assert.Equal(12240U, pageSizes[1].Width!.Value);
        Assert.Equal(15840U, pageSizes[1].Height!.Value);
    }

    [Fact]
    public void GenericRectangularClipRetainsInvoiceTextInEditablePowerPoint() {
        byte[] source = BuildSingleStreamPdf(
            """
            q
            0 0 m
            240 0 l
            240 200 l
            0 200 l
            0 0 l
            h
            W n
            BT
            /F1 12 Tf
            20 165 Td
            (INVOICE INV-1001) Tj
            ET
            BT
            /F1 10 Tf
            20 130 Td
            (Service) Tj
            ET
            BT
            /F1 10 Tf
            150 130 Td
            (120.00) Tj
            ET
            Q
            """,
            "<< /Font << /F1 5 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        Assert.NotEmpty(logical.TextBlocks);
        Assert.All(logical.TextBlocks.SelectMany(static block => block.Spans), static span =>
            Assert.True(span.CanProjectCompleteText(200D)));
        PdfPowerPointConversionResult result = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (result.Value) {
            PdfPowerPointEditablePageEntry page = Assert.Single(result.Report.EditablePages);
            Assert.True(page.TextBoxCount > 0);
            Assert.Equal(0, page.OmittedTextCount);
        }
    }

    [Fact]
    public void WrappedInvoiceGridFlowsThroughAllEditableReverseConversions() {
        byte[] source = BuildSingleStreamPdf(
            """
            q
            0 0 m
            240 0 l
            240 200 l
            0 200 l
            0 0 l
            h
            W n
            BT /F2 7 Tf 205 152 Td (Net) Tj ET
            BT /F2 7 Tf 15 160 Td (Product) Tj ET
            BT /F2 7 Tf 88 160 Td (Details) Tj ET
            BT /F2 7 Tf 143 160 Td (Qty) Tj ET
            BT /F2 7 Tf 162 160 Td (Unit) Tj ET
            BT /F2 7 Tf 205 146 Td (amount) Tj ET
            BT /F1 7 Tf 15 130 Td (Managed) Tj ET
            BT /F1 7 Tf 15 120 Td (Service A) Tj ET
            BT /F1 7 Tf 88 120 Td (Monthly) Tj ET
            BT /F1 7 Tf 143 120 Td (2) Tj ET
            BT /F1 7 Tf 162 120 Td (25.00 PLN) Tj ET
            BT /F1 7 Tf 205 120 Td (50.00 PLN) Tj ET
            BT /F1 7 Tf 15 110 Td (support) Tj ET
            BT /F1 7 Tf 15 90 Td (Priority) Tj ET
            BT /F1 7 Tf 15 80 Td (Service B) Tj ET
            BT /F1 7 Tf 88 80 Td (Annual) Tj ET
            BT /F1 7 Tf 143 80 Td (1) Tj ET
            BT /F1 7 Tf 162 80 Td (75.00 PLN) Tj ET
            BT /F1 7 Tf 205 80 Td (75.00 PLN) Tj ET
            BT /F1 7 Tf 15 70 Td (response) Tj ET
            BT /F1 7 Tf 15 50 Td (Archive) Tj ET
            BT /F1 7 Tf 88 45 Td (Weekly) Tj ET
            BT /F1 7 Tf 143 40 Td (1) Tj ET
            BT /F1 7 Tf 162 40 Td (10.00 PLN) Tj ET
            BT /F1 7 Tf 205 40 Td (10.00 PLN) Tj ET
            BT /F1 7 Tf 15 30 Td (retention) Tj ET
            Q
            """,
            "<< /Font << /F1 5 0 R /F2 6 0 R >> >>",
            "5 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj",
            "6 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>\nendobj");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfLogicalTable table = Assert.Single(
            logical.Tables,
            static candidate => candidate.DetectionKind == "wrapped-positioned-cells-bounded");
        PdfLogicalTableData data = PdfLogicalTableAnalysis.Extract(table);

        Assert.Equal(5, data.Structure.ColumnCount);
        Assert.Equal(3, data.Rows.Count);
        Assert.Equal("Net amount", data.Columns[4]);
        Assert.Equal("Archive retention", data.Rows[2][0]);
        Assert.Equal("Weekly", data.Rows[2][1]);
        Assert.Equal("10.00 PLN", data.Rows[2][4]);
        Assert.All(logical.TextBlocks.SelectMany(static block => block.Spans), static span =>
            Assert.True(span.CanProjectCompleteText(200D)));

        PdfWordConversionResult word = logical.ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        using (word.Value) {
            using WordprocessingDocument wordPackage = WordprocessingDocument.Open(new MemoryStream(word.Value.ToBytes()), false);
            DocumentFormat.OpenXml.Wordprocessing.Table importedTable = Assert.Single(
                wordPackage.MainDocumentPart!.Document!.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.Table>(),
                static candidate => candidate.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableGrid>()
                    .Any(grid => grid.ChildElements.Count == 5));
            Assert.All(importedTable.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>(), static paragraph => {
                DocumentFormat.OpenXml.Wordprocessing.SpacingBetweenLines? spacing =
                    paragraph.ParagraphProperties?.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.SpacingBetweenLines>();
                Assert.Equal("0", spacing?.Before?.Value);
                Assert.Equal("0", spacing?.After?.Value);
            });
        }

        PdfHtmlConversionResult html = logical.ToHtmlResult(new PdfHtmlExportOptions());
        Assert.Contains("<table", html.Value, StringComparison.Ordinal);
        Assert.Contains("50.00 PLN", html.Value, StringComparison.Ordinal);

        PdfExcelTableImportResult excel = logical.ConvertToExcelWithEvidence(new PdfExcelExportOptions {
            NumericCulture = System.Globalization.CultureInfo.InvariantCulture
        });
        using (excel.Value) {
            PdfExcelTableImportEntry excelEntry = Assert.Single(
                excel.Report.Entries,
                static entry => entry.DetectionKind == "wrapped-positioned-cells-bounded");
            Assert.Equal(
                new[] {
                    ExcelPdfTableColumnKind.Text,
                    ExcelPdfTableColumnKind.Text,
                    ExcelPdfTableColumnKind.Number,
                    ExcelPdfTableColumnKind.Currency,
                    ExcelPdfTableColumnKind.Currency
                },
                excelEntry.ColumnKinds);
            Assert.Equal(new string?[] { null, null, null, "PLN", "PLN" }, excelEntry.CurrencyTokens);
            Assert.Equal(
                new PdfLogicalCurrencyAffixPosition?[] {
                    null,
                    null,
                    null,
                    PdfLogicalCurrencyAffixPosition.Suffix,
                    PdfLogicalCurrencyAffixPosition.Suffix
                },
                excelEntry.CurrencyAffixPositions);
            Assert.Equal(new bool?[] { null, null, null, true, true }, excelEntry.CurrencyAffixUsesSpacing);

            using SpreadsheetDocument excelPackage = SpreadsheetDocument.Open(
                new MemoryStream(excel.Value.ToBytes()),
                false);
            WorkbookPart workbookPart = excelPackage.WorkbookPart!;
            S.NumberingFormat currencyFormat = Assert.Single(
                workbookPart.WorkbookStylesPart!.Stylesheet!.NumberingFormats!
                    .Elements<S.NumberingFormat>(),
                static format => format.FormatCode?.Value?.Contains("\"PLN\"", StringComparison.Ordinal) == true);
            S.Sheet importedSheet = Assert.Single(
                workbookPart.Workbook!.Sheets!.Elements<S.Sheet>(),
                sheet => string.Equals(sheet.Name?.Value, excelEntry.SheetName, StringComparison.Ordinal));
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(importedSheet.Id!.Value!);
            S.Cell[] currencyCells = worksheetPart.Worksheet!.Descendants<S.Cell>()
                .Where(static cell =>
                    cell.CellReference?.Value is string reference &&
                    reference.Length >= 2 &&
                    (reference[0] == 'D' || reference[0] == 'E') &&
                    reference != "D1" && reference != "E1")
                .ToArray();
            Assert.Equal(6, currencyCells.Length);
            Assert.All(currencyCells, cell => {
                S.CellFormat cellFormat = workbookPart.WorkbookStylesPart.Stylesheet.CellFormats!
                    .Elements<S.CellFormat>()
                    .ElementAt((int)cell.StyleIndex!.Value);
                Assert.Equal(currencyFormat.NumberFormatId!.Value, cellFormat.NumberFormatId!.Value);
                Assert.DoesNotContain("PLN", cell.CellValue?.Text ?? string.Empty, StringComparison.Ordinal);
            });
        }

        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (powerPoint.Value) {
            PdfPowerPointEditablePageEntry page = Assert.Single(powerPoint.Report.EditablePages);
            Assert.Equal(1, page.TableCount);
            Assert.Equal(0, page.OmittedTextCount);
            using var presentationStream = new MemoryStream();
            powerPoint.Value.Save(presentationStream);
            using PresentationDocument presentationPackage = PresentationDocument.Open(
                new MemoryStream(presentationStream.ToArray()),
                false);
            A.Table importedTable = Assert.Single(
                presentationPackage.PresentationPart!.SlideParts
                    .SelectMany(static slidePart => slidePart.Slide!.Descendants<A.Table>()));
            Assert.All(
                importedTable.Descendants<A.RunProperties>(),
                static run => Assert.InRange(run.FontSize?.Value ?? 0, 100, 400000));
            Assert.All(
                importedTable.Descendants<A.BodyProperties>(),
                static body => Assert.NotNull(body.GetFirstChild<A.NormalAutoFit>()));
        }
    }

    [Fact]
    public void ExcelCurrencyFormatsPreserveAffixPlacementAndSpacing() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420D), global::OfficeIMO.OfficeLength.Points(420D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
                },
                // Supply a ruled source table; this test measures spreadsheet value/format semantics.
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11),
                DefaultTableStyle = PdfTableStyles.Light()
            })
            .Table(new[] {
                new[] { "Prefix", "Suffix" },
                new[] { "$1,234", "1,234 KWD" },
                new[] { "$2,345.7", "2,345.750 KWD" },
                new[] { "$3,456.789", "3,456.125 KWD" },
                new[] { "-$4,567.00", "(4,567.500 KWD)" },
                new[] { "$5,678.00-", "5,678.500 KWD-" },
                new[] { "+$6,789.00", "+6,789.500 KWD" },
                new[] { "$+7,890.00", "7,890.500+ KWD" },
                new[] { "$8,901.00+", "8,901.500 KWD+" },
                new[] { "-$0.00", "(0.000 KWD)" },
                new[] { "$0.00-", "0.000 KWD-" }
            }, style: PdfTableStyles.Light())
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfExcelTableImportResult result = logical.ConvertToExcelWithEvidence(new PdfExcelExportOptions {
            NumericCulture = System.Globalization.CultureInfo.InvariantCulture
        });
        using (result.Value) {
            PdfExcelTableImportEntry entry = Assert.Single(result.Report.Entries);
            Assert.Equal(
                new[] { ExcelPdfTableColumnKind.Currency, ExcelPdfTableColumnKind.Currency },
                entry.ColumnKinds);
            Assert.Equal(new string?[] { "$", "KWD" }, entry.CurrencyTokens);
            Assert.Equal(
                new PdfLogicalCurrencyAffixPosition?[] {
                    PdfLogicalCurrencyAffixPosition.Prefix,
                    PdfLogicalCurrencyAffixPosition.Suffix
                },
                entry.CurrencyAffixPositions);
            Assert.Equal(new bool?[] { false, true }, entry.CurrencyAffixUsesSpacing);

            using SpreadsheetDocument package = SpreadsheetDocument.Open(
                new MemoryStream(result.Value.ToBytes()),
                false);
            string[] numberFormats = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.NumberingFormats!
                .Elements<S.NumberingFormat>()
                .Select(static format => format.FormatCode?.Value ?? string.Empty)
                .ToArray();
            Assert.Contains("\"$\"#,##0", numberFormats);
            Assert.Contains("\"$\"#,##0.0", numberFormats);
            Assert.Contains("\"$\"#,##0.00;\"-\"\"$\"#,##0.00", numberFormats);
            Assert.Contains("\"$\"#,##0.00;\"$\"#,##0.00\"-\"", numberFormats);
            Assert.Contains("\"$\"#,##0.000", numberFormats);
            Assert.Contains("#,##0 \"KWD\"", numberFormats);
            Assert.Contains("#,##0.000 \"KWD\"", numberFormats);

            WorkbookPart workbookPart = package.WorkbookPart!;
            S.Sheet importedSheet = Assert.Single(workbookPart.Workbook!.Sheets!.Elements<S.Sheet>());
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(importedSheet.Id!.Value!);
            Dictionary<string, S.Cell> cells = worksheetPart.Worksheet!.Descendants<S.Cell>()
                .ToDictionary(static cell => cell.CellReference!.Value!);
            Assert.Equal(
                -4567M,
                decimal.Parse(cells["A5"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                -4567.5M,
                decimal.Parse(cells["B5"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                -5678M,
                decimal.Parse(cells["A6"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                -5678.5M,
                decimal.Parse(cells["B6"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                6789M,
                decimal.Parse(cells["A7"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                6789.5M,
                decimal.Parse(cells["B7"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                7890M,
                decimal.Parse(cells["A8"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                7890.5M,
                decimal.Parse(cells["B8"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                8901M,
                decimal.Parse(cells["A9"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal(
                8901.5M,
                decimal.Parse(cells["B9"].CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture));
            Assert.Equal("\"$\"#,##0.00;\"-\"\"$\"#,##0.00", GetCellNumberFormat("A5"));
            Assert.Equal("#,##0.000 \"KWD\";\"(\"#,##0.000 \"KWD\"\")\"", GetCellNumberFormat("B5"));
            Assert.Equal("\"$\"#,##0.00;\"$\"#,##0.00\"-\"", GetCellNumberFormat("A6"));
            Assert.Equal("#,##0.000 \"KWD\";#,##0.000 \"KWD\"\"-\"", GetCellNumberFormat("B6"));
            Assert.Equal("\"+\"\"$\"#,##0.00", GetCellNumberFormat("A7"));
            Assert.Equal("\"+\"#,##0.000 \"KWD\"", GetCellNumberFormat("B7"));
            Assert.Equal("\"$\"\"+\"#,##0.00", GetCellNumberFormat("A8"));
            Assert.Equal("#,##0.000\"+\" \"KWD\"", GetCellNumberFormat("B8"));
            Assert.Equal("\"$\"#,##0.00\"+\"", GetCellNumberFormat("A9"));
            Assert.Equal("#,##0.000 \"KWD\"\"+\"", GetCellNumberFormat("B9"));
            Assert.Equal(
                "\"$\"#,##0.00;\"-\"\"$\"#,##0.00;\"-\"\"$\"#,##0.00",
                GetCellNumberFormat("A10"));
            Assert.Equal(
                "#,##0.000 \"KWD\";\"(\"#,##0.000 \"KWD\"\")\";\"(\"#,##0.000 \"KWD\"\")\"",
                GetCellNumberFormat("B10"));
            Assert.Equal(
                "\"$\"#,##0.00;\"$\"#,##0.00\"-\";\"$\"#,##0.00\"-\"",
                GetCellNumberFormat("A11"));
            Assert.Equal(
                "#,##0.000 \"KWD\";#,##0.000 \"KWD\"\"-\";#,##0.000 \"KWD\"\"-\"",
                GetCellNumberFormat("B11"));

            string GetCellNumberFormat(string reference) {
                S.Cell cell = cells[reference];
                S.CellFormat cellFormat = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!
                    .Elements<S.CellFormat>()
                    .ElementAt((int)cell.StyleIndex!.Value);
                uint numberFormatId = cellFormat.NumberFormatId!.Value;
                return package.WorkbookPart.WorkbookStylesPart.Stylesheet.NumberingFormats!
                    .Elements<S.NumberingFormat>()
                    .Single(format => format.NumberFormatId!.Value == numberFormatId)
                    .FormatCode!.Value!;
            }
        }
    }

    [Fact]
    public void ExcelKeepsCurrencyAffixedPercentValuesAsText() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300D), global::OfficeIMO.OfficeLength.Points(240D)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
                },
                // Supply a ruled source table; this test measures spreadsheet value/format semantics.
                DefaultFont = PdfStandardFont.Helvetica,
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(11),
                DefaultTableStyle = PdfTableStyles.Light()
            })
            .Table(new[] {
                new[] { "Rate", "Description" },
                new[] { "$5%", "First" },
                new[] { "€10%", "Second" }
            }, style: PdfTableStyles.Light())
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfExcelTableImportResult result = logical.ConvertToExcelWithEvidence(new PdfExcelExportOptions {
            NumericCulture = System.Globalization.CultureInfo.InvariantCulture
        });
        using (result.Value) {
            PdfExcelTableImportEntry entry = Assert.Single(result.Report.Entries);
            Assert.Equal(
                new[] { ExcelPdfTableColumnKind.Text, ExcelPdfTableColumnKind.Text },
                entry.ColumnKinds);

            using SpreadsheetDocument package = SpreadsheetDocument.Open(
                new MemoryStream(result.Value.ToBytes()),
                false);
            WorkbookPart workbookPart = package.WorkbookPart!;
            S.Sheet sheet = Assert.Single(workbookPart.Workbook!.Sheets!.Elements<S.Sheet>());
            WorksheetPart worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!.Value!);
            Dictionary<string, S.Cell> cells = worksheetPart.Worksheet!.Descendants<S.Cell>()
                .ToDictionary(static cell => cell.CellReference!.Value!);

            Assert.Equal("$5%", ReadText(cells["A2"]));
            Assert.Equal("€10%", ReadText(cells["A3"]));

            string ReadText(S.Cell cell) {
                if (cell.DataType?.Value == S.CellValues.SharedString) {
                    int index = int.Parse(cell.CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture);
                    return workbookPart.SharedStringTablePart!.SharedStringTable!
                        .Elements<S.SharedStringItem>()
                        .ElementAt(index)
                        .InnerText;
                }
                if (cell.DataType?.Value == S.CellValues.InlineString) {
                    return cell.InlineString?.InnerText ?? string.Empty;
                }
                Assert.Equal(S.CellValues.String, cell.DataType!.Value);
                return cell.CellValue!.Text;
            }
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void TableOnlyReportsUnpreservedSourceSecurityAndPageLabels(bool encrypted, bool labelled) {
        var options = new PdfCreateOptions { IncludePageLabels = labelled, PageLabelPrefix = "INV-" };
        if (encrypted) options.Encryption(new PdfStandardEncryptionOptions("open") { OwnerPassword = "owner" });
        byte[] bytes = PdfDocument.Create(options)
            .Table(new[] { new[] { "Item", "Amount" }, new[] { "Service", "25.00" } })
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocument.Load(new System.IO.MemoryStream(bytes),
            encrypted ? new PdfLoadOptions { Password = "owner" } : null).Read();
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);
        Assert.Equal(encrypted, scope.HasSourceSecurityState);
        Assert.Equal(labelled ? 1 : 0, scope.PageLabelCount);

        PdfExcelTableImportResult excel = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence();
        using (excel.Value)
        using (powerPoint.Value) {
            // The synthetic table can already report other content loss; assert these
            // source-level omissions independently of that baseline.
            if (encrypted || labelled) {
                Assert.True(excel.HasLoss);
                Assert.True(powerPoint.HasLoss);
                Assert.True(powerPoint.Report.HasOmittedPageContent);
            }
            if (encrypted) Assert.Contains(powerPoint.Warnings,
                static warning => warning.Code == "pdf-source-security-not-reconstructed" &&
                                  warning.LossKind == OfficeConversionLossKind.Omission);
            if (labelled) Assert.Contains(powerPoint.Warnings,
                static warning => warning.Code == "pdf-page-labels-not-reconstructed" &&
                                  warning.LossKind == OfficeConversionLossKind.Omission);
        }
        if (!encrypted && !labelled) return;

        string code = encrypted ? "pdf-source-security-not-reconstructed" : "pdf-page-labels-not-reconstructed";
        PdfWordConversionResult word = logical.ConvertToWordWithEvidence();
        PdfHtmlConversionResult html = logical.ToHtmlResult();
        PdfPowerPointConversionResult editable = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        using (word.Value)
        using (editable.Value) {
            Assert.Contains(word.Report.Warnings, warning => warning.Code == code &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(html.Report.Warnings, warning => warning.Code == code &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(editable.Warnings, warning => warning.Code == code &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }

        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(bytes),
            encrypted ? new PdfLoadOptions { Password = "owner" } : null);
        PdfWordConversionResult visualWord = opened.ConvertToWordWithEvidence(PdfWordExportOptions.CreateVisualPages());
        PdfPowerPointConversionResult visualPowerPoint = opened.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateVisualPages());
        PdfPowerPointConversionResult hybridPowerPoint = opened.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateHybrid());
        using (visualWord.Value)
        using (visualPowerPoint.Value)
        using (hybridPowerPoint.Value) {
            Assert.Contains(visualWord.Report.Warnings, warning => warning.Code == code &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(visualPowerPoint.Warnings, warning => warning.Code == code &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(hybridPowerPoint.Warnings, warning => warning.Code == code &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public async Task TableConversionAsyncWrites_HonorPreCanceledTokens() {
        using PdfDocument source = CreateSourceDocument();
        PdfDocumentReadResult logical = source.Read();
        using var destination = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            source.SaveAsWordAsync(destination, PdfWordExportOptions.CreateTablesOnly(), cancellation.Token));
        Assert.Equal(0, destination.Length);
    }

    [Fact]
    public async Task TableConversionAsyncWrites_ObserveMethodCancellation() {
        using PdfDocument source = CreateSourceDocument();
        PdfDocumentReadResult logical = source.Read();
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Opened cancellation proof"))
            .ToBytes()));
        using var methodCancellation = new CancellationTokenSource();
        methodCancellation.Cancel();

        var wordOptions = PdfWordExportOptions.CreateTablesOnly();
        var excelOptions = new PdfExcelExportOptions();
        var powerPointOptions = PdfPowerPointExportOptions.CreateEditableTables();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            source.SaveAsWordAsync(new MemoryStream(), wordOptions, methodCancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            source.SaveAsExcelAsync(new MemoryStream(), excelOptions, methodCancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            source.SaveAsPowerPointAsync(new MemoryStream(), powerPointOptions, methodCancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            opened.SaveAsWordAsync(new MemoryStream(), wordOptions, methodCancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            opened.SaveAsExcelAsync(new MemoryStream(), excelOptions, methodCancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            opened.SaveAsPowerPointAsync(new MemoryStream(), powerPointOptions, methodCancellation.Token));
    }

    [Fact]
    public void TableScopeAnalysisReportsIncompleteClassificationWhenBudgetIsExhausted() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .KeyValueTable(new[] {
                PdfKeyValueRow.Text("InvoiceId", "INV-001"),
                PdfKeyValueRow.Text("Customer", "Evotec"),
                PdfKeyValueRow.Text("Due", "2026-06-30")
            }, style: new PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(170) },
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        });
        Assert.NotEmpty(logical.Pages[0].Tables);

        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(
            logical,
            maxComparisons: 0);

        Assert.True(scope.AnalysisTruncated);
        Assert.True(scope.HasOmittedPageContent);
        Assert.Equal(0, scope.NonTableTextBlockCount);
    }

    [Fact]
    public void TableConversions_ReportOmittedVectorGraphics() {
        byte[] source = PdfDocument.Create()
            .Rectangle(
                120,
                40,
                strokeColor: global::OfficeIMO.OfficeColor.FromRgb(0, 64, 128),
                strokeWidth: 2,
                fillColor: global::OfficeIMO.OfficeColor.FromRgb(204, 238, 255))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfExcelTableImportResult excelResult = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPointResult = logical.ConvertToPowerPointWithEvidence();

        Assert.Empty(logical.TextBlocks);
        Assert.Empty(logical.Images);
        Assert.True(logical.Pages[0].VectorPrimitiveCount > 0);
        Assert.True(excelResult.HasOmittedPageContent);
        Assert.True(powerPointResult.HasOmittedPageContent);
        Assert.True(excelResult.Report.SourceScope.VectorPrimitiveCount > 0);
        Assert.NotNull(powerPointResult.Report.SourceScope);
        Assert.Equal(
            excelResult.Report.SourceScope.VectorPrimitiveCount,
            powerPointResult.Report.SourceScope!.VectorPrimitiveCount);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public void TableConversions_ReportDocumentLevelFormsWithoutPageWidgets(bool useXfa, bool unplacedWidget) {
        byte[] source = BuildDocumentLevelFormPdf(useXfa, unplacedWidget);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfDocumentInfo logicalInfo = PdfDocument.Load(source).Inspect();
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);

        Assert.Empty(logical.FormWidgets);
        Assert.Equal(useXfa ? 0 : 1, scope.FormFieldCount);
        Assert.Equal(useXfa, scope.HasAcroFormXfa);
        Assert.Equal(1, scope.FormContentCount);
        Assert.Equal(useXfa ? 0 : 1, scope.UnplacedFormFieldCount);
        if (unplacedWidget) {
            Assert.Single(logicalInfo.FormFields[0].Widgets);
            Assert.Null(logicalInfo.FormFields[0].Widgets[0].PageNumber);
        }
        Assert.True(scope.HasOmittedPageContent);

        PdfHtmlConversionResult htmlResult = logical.ToHtmlResult();
        Assert.Equal(useXfa ? 0 : 1, htmlResult.Summary.FormFieldCount);
        Assert.True(htmlResult.HasLoss);
        Assert.Contains(htmlResult.Report.Warnings, warning =>
            warning.Code == (useXfa ? OfficeDiagnosticCodes.AcroFormXfaDetected : OfficeDiagnosticCodes.PdfFormDefinitionsOmitted));

        PdfPowerPointConversionResult hybridPowerPointResult = PdfDocument.Load(new System.IO.MemoryStream(source)).ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateHybrid());

        PdfExcelTableImportResult excelResult = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPointResult = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableTables());
        PdfPowerPointConversionResult editablePowerPointResult = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        PdfWordConversionResult wordResult = logical.ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        PdfWordConversionResult visualWord = PdfDocument.Load(new System.IO.MemoryStream(source)).ConvertToWordWithEvidence(
            PdfWordExportOptions.CreateVisualPages());
        PdfPowerPointConversionResult visualPowerPoint = PdfDocument.Load(new System.IO.MemoryStream(source)).ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateVisualPages());
        using (visualWord.Value)
        using (visualPowerPoint.Value) {
            Assert.True(visualPowerPoint.Report.HasOmittedPageContent);
            Assert.Contains(visualWord.Report.Warnings, static warning =>
                warning.Code == "pdf-form-definitions-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(visualPowerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-form-definitions-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
        using (wordResult.Value)
        using (excelResult.Value)
        using (powerPointResult.Value)
        using (editablePowerPointResult.Value) {
            using (hybridPowerPointResult.Value) {
                Assert.True(hybridPowerPointResult.Report.HasOmittedPageContent);
                Assert.True(hybridPowerPointResult.Report.HasLoss);
                Assert.Contains(hybridPowerPointResult.Report.Warnings, static warning =>
                    warning.Code == "pdf-form-definitions-not-reconstructed" &&
                    warning.LossKind == OfficeConversionLossKind.Omission);
            }
            Assert.True(wordResult.Report.HasLoss);
            Assert.True(excelResult.Report.HasLoss);
            Assert.True(powerPointResult.Report.HasLoss);
            Assert.True(editablePowerPointResult.Report.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(() => wordResult.ThrowIfLoss());
            Assert.ThrowsAny<OfficeConversionException>(() => excelResult.ThrowIfLoss());
            Assert.ThrowsAny<OfficeConversionException>(() => powerPointResult.ThrowIfLoss());
            Assert.Contains(wordResult.Report.Warnings, static warning =>
                warning.Code == "pdf-form-definitions-not-reconstructed");
            Assert.Contains(powerPointResult.Report.Warnings, static warning =>
                warning.Code == "pdf-form-definitions-not-reconstructed");
            Assert.Contains(editablePowerPointResult.Report.Warnings, static warning =>
                warning.Code == "pdf-forms-not-reconstructed");
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SelectedPageConversionsReportUnplacedDocumentFormDefinitions(bool unplacedWidget) {
        byte[] source = BuildDocumentLevelFormPdf(useXfa: false, unplacedWidget: unplacedWidget, twoPages: true);
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentReadResult selected = opened.Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.From(1)
        });
        Assert.Empty(selected.Catalog.FormFields);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(selected);
        Assert.Equal(1, scope.FormFieldCount);
        Assert.Equal(1, scope.UnplacedFormFieldCount);

        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(new PdfWordExportOptions {
            ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) }
        });
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-form-definitions-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["UnplacedFieldCount"] == "1");
        }

        PdfHtmlConversionResult html = opened.ToHtmlResult(new PdfHtmlExportOptions {
            PageSelector = OfficePageSelector.FromRange(1, 1)
        });
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfFormDefinitionsOmitted &&
            warning.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void SelectedPageTableScopeDoesNotCountFormsOnlyOnOtherPages() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("First page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page"))
            .ToBytes();
        byte[] withForm = PdfAcroFormEditor.Edit(source, edit => edit.Create(new PdfFormFieldCreateOptions {
            Name = "SecondPageOnly",
            Kind = PdfFormFieldCreationKind.Text,
            PageNumber = 2,
            X = 72,
            Y = 500,
            Width = 180,
            Height = 24
        })).ToBytes();
        PdfDocumentReadResult selected = PdfDocument.Load(new System.IO.MemoryStream(withForm)).Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.From(1)
        });

        Assert.Empty(selected.Catalog.FormFields);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(selected);
        Assert.Equal(0, scope.FormFieldCount);
        Assert.Equal(0, scope.UnplacedFormFieldCount);

        PdfDocumentReadResult full = PdfDocumentReadResult.Load(withForm);
        var firstPageOptions = PdfPowerPointExportOptions.CreateEditableTables();
        firstPageOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfPowerPointConversionResult firstPagePowerPoint = full.ConvertToPowerPointWithEvidence(firstPageOptions);
        using (firstPagePowerPoint.Value) {
            Assert.Equal(0, firstPagePowerPoint.Report.SourceScope!.FormFieldCount);
            Assert.DoesNotContain(firstPagePowerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-forms-and-controls-not-editable");
        }

        var secondPageOptions = PdfPowerPointExportOptions.CreateEditableTables();
        secondPageOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(2) };
        PdfPowerPointConversionResult secondPagePowerPoint = full.ConvertToPowerPointWithEvidence(secondPageOptions);
        using (secondPagePowerPoint.Value) {
            Assert.Equal(1, secondPagePowerPoint.Report.SourceScope!.FormFieldCount);
            Assert.True(secondPagePowerPoint.HasLoss);
        }
    }

    [Fact]
    public void SelectedPageConversionsDoNotReportOpenActionTargetingExcludedPage() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions().OpenAction(pageNumber: 2))
            .Paragraph(paragraph => paragraph.AddText("First page"))
            .PageBreak()
            .Paragraph(paragraph => paragraph.AddText("Second page"))
            .ToBytes();
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(source));
        PdfDocumentReadResult full = opened.Read();
        Assert.True(PdfLogicalTableAnalysis.AnalyzeExtractionScope(full).DocumentActionCount > 0);

        PdfDocumentReadResult selected = opened.Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.From(1)
        });
        Assert.Null(selected.Catalog.OpenAction);
        Assert.Equal(0, PdfLogicalTableAnalysis.AnalyzeExtractionScope(selected).DocumentActionCount);

        PdfWordConversionResult word = opened.ConvertToWordWithEvidence(new PdfWordExportOptions {
            ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) }
        });
        PdfDocumentReadResult projected = full.ProjectPages(OfficePageSelector.From(1), "selection");
        Assert.Equal(0, PdfLogicalTableAnalysis.AnalyzeExtractionScope(projected).DocumentActionCount);
        PdfWordConversionResult projectedWord = projected.ConvertToWordWithEvidence(new PdfWordExportOptions());
        PdfHtmlConversionResult html = opened.ToHtmlResult(new PdfHtmlExportOptions {
            PageSelector = OfficePageSelector.FromRange(1, 1)
        });
        var visualWordOptions = PdfWordExportOptions.CreateVisualPages();
        visualWordOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfWordConversionResult visualWord = opened.ConvertToWordWithEvidence(visualWordOptions);
        var visualPowerPointOptions = PdfPowerPointExportOptions.CreateVisualPages();
        visualPowerPointOptions.ReadOptions = new PdfLoadOptions { PageSelector = OfficePageSelector.From(1) };
        PdfPowerPointConversionResult visualPowerPoint = opened.ConvertToPowerPointWithEvidence(visualPowerPointOptions);
        using (word.Value)
        using (projectedWord.Value)
        using (visualWord.Value)
        using (visualPowerPoint.Value) {
            Assert.DoesNotContain(word.Report.Warnings, static warning =>
                warning.Code == "pdf-catalog-actions-not-reconstructed");
            Assert.DoesNotContain(projectedWord.Report.Warnings, static warning =>
                warning.Code == "pdf-catalog-actions-not-reconstructed");
            Assert.DoesNotContain(visualWord.Report.Warnings, static warning =>
                warning.Code == "pdf-catalog-actions-not-reconstructed");
            Assert.DoesNotContain(visualPowerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-document-actions-not-reconstructed");
        }
        Assert.DoesNotContain(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfDocumentActionsOmitted);
    }

    [Fact]
    public void TableConversionsReportOmittedTaggedStructureWithoutVisiblePageContent() {
        byte[] source = System.Text.Encoding.ASCII.GetBytes(string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R /MarkInfo << /Marked true >> /StructTreeRoot 5 0 R >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 200] /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length 0 >>", "stream", string.Empty, "endstream", "endobj",
            "5 0 obj", "<< /Type /StructTreeRoot /K [6 0 R] >>", "endobj",
            "6 0 obj", "<< /Type /StructElem /S /P /P 5 0 R /K [] >>", "endobj",
            "trailer", "<< /Root 1 0 R >>", "%%EOF"
        }) + "\n");
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfDocumentInfo logicalInfo = PdfDocument.Load(source).Inspect();
        Assert.NotNull(logicalInfo.TaggedContent);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);
        Assert.True(scope.HasTaggedContent);
        Assert.Equal(0, scope.NonTableTextBlockCount);
        Assert.Equal(0, scope.FormContentCount);
        Assert.True(scope.HasOmittedPageContent);

        PdfExcelTableImportResult excel = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableTables());
        PdfPowerPointConversionResult editablePowerPoint = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        PdfPowerPointConversionResult hybridPowerPoint = PdfDocument.Load(new System.IO.MemoryStream(source)).ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateHybrid());
        using (excel.Value)
        using (powerPoint.Value)
        using (editablePowerPoint.Value)
        using (hybridPowerPoint.Value) {
            Assert.True(excel.HasLoss);
            Assert.True(powerPoint.HasLoss);
            Assert.True(editablePowerPoint.HasLoss);
            Assert.True(hybridPowerPoint.HasLoss);
            Assert.True(excel.Report.SourceScope.HasTaggedContent);
            Assert.True(powerPoint.Report.SourceScope!.HasTaggedContent);
            Assert.Contains(powerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-tagged-structure-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(editablePowerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-tagged-structure-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
            Assert.Contains(hybridPowerPoint.Report.Warnings, static warning =>
                warning.Code == "pdf-tagged-structure-not-reconstructed" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void SelectedPageTableScopeCountsMixedPlacedAndUnplacedFieldOnce() {
        byte[] source = BuildDocumentLevelFormPdf(useXfa: false, twoPages: true, mixedWidgets: true);
        PdfDocumentReadResult selected = PdfDocument.Load(new System.IO.MemoryStream(source)).Read(new PdfLoadOptions {
            PageSelector = OfficePageSelector.From(1)
        });

        PdfFormField field = Assert.Single(selected.Catalog.FormFields);
        Assert.False(field.HasUnplacedContent);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(selected);
        Assert.Equal(1, scope.FormFieldCount);
        Assert.Equal(1, scope.UnplacedFormFieldCount);
    }

    [Fact]
    public void TableScopeIncludesDocumentOutlinesAndAttachments() {
        byte[] source = PdfDocument.Create(new PdfCreateOptions { CreateOutlineFromHeadings = true })
            .AttachFile("invoice.xml", System.Text.Encoding.UTF8.GetBytes("<invoice />"), "application/xml")
            .H1("Invoice")
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);

        Assert.True(scope.OutlineCount > 0);
        Assert.Equal(1, scope.AttachmentCount);
        Assert.True(scope.HasOmittedPageContent);

        PdfExcelTableImportResult excelResult = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult powerPointResult = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableTables());
        PdfPowerPointConversionResult hybridResult = PdfDocument.Load(new System.IO.MemoryStream(source)).ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateHybrid());
        using (excelResult.Value)
        using (powerPointResult.Value)
        using (hybridResult.Value) {
            Assert.True(excelResult.Report.HasLoss);
            Assert.True(powerPointResult.Report.HasLoss);
            Assert.True(hybridResult.Report.HasLoss);
            Assert.Contains(hybridResult.Report.Warnings, static warning =>
                warning.Code == "pdf-outlines-not-reconstructed");
            Assert.Contains(hybridResult.Report.Warnings, static warning =>
                warning.Code == "pdf-attachments-not-reconstructed");
        }
    }

    [Fact]
    public void WordConversionReportsDisabledPopulatedMetadata() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(PdfDocument.Create().ToBytes());
        logical.Metadata.Title = "Invoice";
        logical.Metadata.Author = "Accounts payable";
        PdfWordConversionResult result = logical.ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        using (result.Value) {
            Assert.True(result.Report.HasLoss);
            Assert.Contains(result.Report.Warnings, static warning =>
                warning.Code == "pdf-metadata-not-imported" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["PropertyCount"] == "2");
        }


        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Invoice"))
            .ToBytes())).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Invoice" }));
        PdfWordExportOptions visualOptions = PdfWordExportOptions.CreateVisualPages();
        visualOptions.IncludeMetadata = false;
        PdfWordConversionResult visualResult = opened.ConvertToWordWithEvidence(visualOptions);
        using (visualResult.Value) {
            Assert.Contains(visualResult.Report.Warnings, static warning =>
                warning.Code == "pdf-metadata-not-imported" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
    }

    [Fact]
    public void WordAndHtmlReportUnsupportedInfoAndXmpMetadata() {
        PdfDocumentReadResult infoMetadata = PdfDocumentReadResult.Load(PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Metadata source"))
            .ToBytes());
        infoMetadata.Metadata.Created = new DateTimeOffset(2026, 9, 16, 0, 0, 0, TimeSpan.Zero);
        PdfWordConversionResult word = infoMetadata.ConvertToWordWithEvidence(new PdfWordExportOptions());
        PdfHtmlConversionResult html = infoMetadata.ToHtmlResult(new PdfHtmlExportOptions());
        using (word.Value) {
            Assert.Contains(word.Report.Warnings, static warning =>
                warning.Code == "pdf-metadata-not-imported" &&
                warning.LossKind == OfficeConversionLossKind.Omission &&
                warning.Details["UnsupportedPropertyCount"] == "1");
        }
        Assert.Contains(html.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfMetadataOmitted &&
            warning.LossKind == OfficeConversionLossKind.Omission);

        byte[] xmpSource = PdfDocument.Create(new PdfCreateOptions().PdfAIdentification(3, "B"))
            .Paragraph(paragraph => paragraph.AddText("XMP source"))
            .ToBytes();
        PdfDocumentReadResult xmp = PdfDocumentReadResult.Load(xmpSource);
        PdfDocumentInfo xmpInfo = PdfDocument.Load(xmpSource).Inspect();
        Assert.NotNull(xmpInfo.XmpMetadata);
        PdfWordConversionResult xmpWord = xmp.ConvertToWordWithEvidence(new PdfWordExportOptions());
        PdfHtmlConversionResult xmpHtml = xmp.ToHtmlResult(new PdfHtmlExportOptions());
        using (xmpWord.Value) {
            Assert.Contains(xmpWord.Report.Warnings, static warning =>
                warning.Code == "pdf-metadata-not-imported" &&
                warning.LossKind == OfficeConversionLossKind.Omission);
        }
        Assert.Contains(xmpHtml.Report.Warnings, static warning =>
            warning.Code == OfficeDiagnosticCodes.PdfMetadataOmitted &&
            warning.LossKind == OfficeConversionLossKind.Omission);
    }

    [Fact]
    public void TableAndPowerPointConversionsReportOmittedDocumentMetadata() {
        PdfDocument opened = PdfDocument.Load(new System.IO.MemoryStream(PdfDocument.Create()
                .Paragraph(paragraph => paragraph.AddText("Invoice metadata source"))
                .ToBytes())).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Invoice", Author = "Accounts payable" }));
        PdfDocumentReadResult logical = opened.Read();
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);
        Assert.True(scope.HasDocumentMetadata);
        Assert.True(scope.HasOmittedPageContent);

        PdfExcelTableImportResult excel = logical.ConvertToExcelWithEvidence();
        PdfPowerPointConversionResult tables = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableTables());
        PdfPowerPointConversionResult editable = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());
        PdfPowerPointConversionResult hybrid = opened.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateHybrid());
        PdfPowerPointConversionResult visual = opened.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateVisualPages());
        using (excel.Value)
        using (tables.Value)
        using (editable.Value)
        using (hybrid.Value)
        using (visual.Value) {
            Assert.True(excel.HasLoss);
            Assert.ThrowsAny<OfficeConversionException>(() => excel.ThrowIfLoss());
            Assert.All(new[] { tables, editable, hybrid, visual }, static result => {
                Assert.True(result.HasLoss);
                Assert.True(result.HasOmittedPageContent);
                Assert.Contains(result.Warnings, static warning =>
                    warning.Code == "pdf-metadata-not-reconstructed" &&
                    warning.LossKind == OfficeConversionLossKind.Omission);
                Assert.ThrowsAny<OfficeConversionException>(() => result.ThrowIfLoss());
            });
        }
    }

    [Fact]
    public void LogicalPowerPointEditableContent_CountsEachOmittedVectorOnce() {
        byte[] source = PdfDocument.Create()
            .Rectangle(
                120,
                40,
                strokeColor: global::OfficeIMO.OfficeColor.FromRgb(0, 64, 128),
                strokeWidth: 2,
                fillColor: global::OfficeIMO.OfficeColor.FromRgb(204, 238, 255))
            .ToBytes();
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        PdfPowerPointConversionResult result = logical.ConvertToPowerPointWithEvidence(
            PdfPowerPointExportOptions.CreateEditableContent());

        using (result.Value) {
            Assert.Single(logical.Pages);
            Assert.True(logical.Pages[0].VectorPrimitiveCount > 0);
            Assert.Equal(
                logical.Pages[0].VectorPrimitiveCount,
                result.Report.EditablePages[0].OmittedVectorCount);
        }
    }

    [Fact]
    public void TableConversions_IgnoreInvisibleVectorGraphics() {
        byte[][] sources = {
            BuildSingleStreamPdf("1 0 0 rg\n300 300 40 40 re\nf"),
            BuildSingleStreamPdf(
                "/GS1 gs\n1 0 0 rg\n40 40 40 40 re\nf",
                "<< /ExtGState << /GS1 5 0 R >> >>",
                "5 0 obj\n<< /Type /ExtGState /ca 0 /CA 0 >>\nendobj"),
            BuildSingleStreamPdf("0 0 5 5 re W n\n1 0 0 rg\n40 40 40 40 re\nf"),
            BuildSingleStreamPdf("0 0 m\n100 0 l\n0 100 l\nh\nW n\n1 0 0 rg\n80 80 10 10 re\nf"),
            BuildSingleStreamPdf("0 0 m\n100 0 l\n0 100 l\nh\nW n\n1 0 0 RG\n1 w\n20 90 m\n90 20 l\nS"),
            BuildSingleStreamPdf("0 0 100 100 re\n30 30 40 40 re\nW* n\n1 0 0 rg\n40 40 10 10 re\nf"),
            BuildSingleStreamPdf("1 0 0 rg\n240 40 20 20 re\nf"),
            BuildSingleStreamPdf("40 40 20 20 re\n40 40 20 20 re\nf*"),
            BuildSingleStreamPdf("45 45 10 10 re W n\n1 0 0 RG\n1 w\n20 20 m\n20 80 l\nh\n80 20 l\nS"),
            BuildSingleStreamPdf(
                "/Pattern cs\n/P1 scn\n40 40 40 40 re\nf",
                "<< /Pattern << /P1 5 0 R >> >>",
                "5 0 obj\n<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << >> /Length 0 >>\nstream\n\nendstream\nendobj"),
            BuildSingleStreamPdf(
                "/Pattern cs\n/P1 scn\n40 40 40 40 re\nf",
                "<< /Pattern << /P1 5 0 R >> >>",
                "5 0 obj\n<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /ExtGState << /GS1 6 0 R >> >> /Length 31 >>\nstream\n/GS1 gs\n1 0 0 rg\n0 0 10 10 re\nf\nendstream\nendobj",
                "6 0 obj\n<< /Type /ExtGState /ca 0 /CA 0 >>\nendobj"),
            BuildPatternWithClippedForm(hiddenByClip: true),
            BuildSingleStreamPdf("1 0 0 rg\n1e309 40 20 20 re\nf"),
            BuildSingleStreamPdf("1 0 0 rg\n5 1e309 40 20 20 re\nf"),
            BuildSingleStreamPdf("1 0 0 rg\n5 40 1e309 20 20 re\nf"),
            BuildSingleStreamPdf("1 0 0 rg\n5 40 20 1e309 20 re\nf"),
            BuildSingleStreamPdf("1 0 0 rg\n5 40 20 20 1e309 re\nf")
        };

        Assert.All(sources, source => {
            PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
            PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);

            Assert.Equal(0, logical.Pages[0].VectorPrimitiveCount);
            Assert.Equal(0, scope.VectorPrimitiveCount);
            Assert.False(scope.HasOmittedPageContent);
        });
    }

    [Fact]
    public void TableConversions_MalformedNumbersDoNotSuppressRecoveryOperators() {
        byte[] clearPath = BuildSingleStreamPdf("""
            1 0 0 rg
            40 40 20 20 re
            1e309 n
            f
            """);
        byte[] restoreState = BuildSingleStreamPdf("""
            q
            1000 0 0 1000 0 0 cm
            1e309 Q
            1 0 0 rg
            40 40 20 20 re
            f
            """);

        PdfDocumentReadResult cleared = PdfDocumentReadResult.Load(clearPath);
        PdfDocumentReadResult restored = PdfDocumentReadResult.Load(restoreState);

        Assert.Equal(0, cleared.Pages[0].VectorPrimitiveCount);
        Assert.Equal(1, restored.Pages[0].VectorPrimitiveCount);
    }

    [Fact]
    public void TableConversions_MalformedNestedMarkedContentKeepsOuterHiddenScope() {
        byte[] source = BuildHiddenOptionalContentPdf("""
            /OC /Outer BDC
            1e309 /Span BDC
            EMC
            1 0 0 rg
            40 40 20 20 re
            f
            EMC
            """);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);

        Assert.Equal(0, logical.Pages[0].VectorPrimitiveCount);
        Assert.Equal(0, scope.VectorPrimitiveCount);
    }

    [Fact]
    public void TableConversions_CountStrokesCrossingThePageBoundary() {
        byte[] source = BuildSingleStreamPdf("""
            1 0 0 RG
            4 w
            -2 40 2 20 re
            S
            -2 80 m
            0 90 l
            -2 100 l
            S
            """);
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);

        Assert.Equal(2, logical.Pages[0].VectorPrimitiveCount);
        Assert.Equal(2, scope.VectorPrimitiveCount);
        Assert.True(scope.HasOmittedPageContent);
    }

    [Fact]
    public void TableConversions_CountTilingPatternFormsVisibleWithinNestedClips() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(
            BuildPatternWithClippedForm(hiddenByClip: false));
        PdfTableExtractionScopeReport scope = PdfLogicalTableAnalysis.AnalyzeExtractionScope(logical);

        Assert.Equal(1, logical.Pages[0].VectorPrimitiveCount);
        Assert.Equal(1, scope.VectorPrimitiveCount);
        Assert.True(scope.HasOmittedPageContent);
    }

    [Fact]
    public void VectorVisibility_RestoresClipCurrentPointAfterClosePath() {
        byte[] source = BuildSingleStreamPdf("""
            0 0 m
            10 0 l
            0 10 l
            h
            60 40 l
            60 60 l
            h
            W n
            1 0 0 rg
            49 42 2 2 re
            f
            """);

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        Assert.Equal(1, logical.Pages[0].VectorPrimitiveCount);
    }

    [Fact]
    public void PdfClipIntersection_RestoresCurrentPointAfterClosePath() {
        OfficePathCommand[] commands = {
            OfficePathCommand.MoveTo(0D, 0D),
            OfficePathCommand.LineTo(10D, 0D),
            OfficePathCommand.LineTo(0D, 10D),
            OfficePathCommand.Close(),
            OfficePathCommand.LineTo(60D, 40D),
            OfficePathCommand.LineTo(60D, 60D),
            OfficePathCommand.Close()
        };

        Assert.True(PdfPageClipPath.TryCreatePath(
            commands,
            OfficeFillRule.NonZero,
            out PdfPageClipPath authored));
        PdfPageClipPath resolved = PdfPageClipPath.ResolveActiveClip(
            PdfPageClipPath.Rectangle(0D, 0D, 240D, 200D),
            authored);

        Assert.True(resolved.Width > 50D);
        Assert.True(resolved.Height > 50D);
    }

    [Fact]
    public void VectorVisibility_PreservesCloseContinuationAcrossNestedPathClips() {
        byte[] source = BuildSingleStreamPdf("""
            0 0 m
            100 0 l
            0 100 l
            h
            W n
            0 0 m
            10 0 l
            0 10 l
            h
            60 40 l
            60 60 l
            h
            W n
            1 0 0 rg
            49 42 2 2 re
            f
            """);

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);

        Assert.Equal(1, logical.Pages[0].VectorPrimitiveCount);
    }

    [Fact]
    public void VectorVisibility_CorrelatesSparseTilingPatternWithPaintedCells() {
        const string patternContent = "1 0 0 rg\n0 0 1 10 re\nf";
        byte[] transparentCell = BuildTilingPatternPdf(
            "5 0 1 200 re\nf",
            patternContent);
        byte[] paintedCell = BuildTilingPatternPdf(
            "0 0 1 200 re\nf",
            patternContent);

        Assert.Equal(
            0,
            PdfDocumentReadResult.Load(transparentCell).Pages[0].VectorPrimitiveCount);
        Assert.Equal(
            1,
            PdfDocumentReadResult.Load(paintedCell).Pages[0].VectorPrimitiveCount);
    }

    [Fact]
#if PDF_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void VectorVisibility_ReusedTransparentPatternTileStaysBounded() {
        const int elementCount = 512;
        var patternContent = new System.Text.StringBuilder(elementCount * 24);
        patternContent.Append("/GS1 gs\n1 0 0 rg\n");
        for (int i = 0; i < elementCount; i++) {
            patternContent.Append("0 0 10 10 re\nf\n");
        }

        var pageContent = new System.Text.StringBuilder(elementCount * 24);
        for (int i = 0; i < elementCount; i++) {
            pageContent.Append(i % 24)
                .Append(' ')
                .Append((i / 24) % 20)
                .Append(" 1 1 re\nf\n");
        }

        byte[] source = BuildTilingPatternPdf(
            pageContent.ToString(),
            patternContent.ToString(),
            "<< /ExtGState << /GS1 6 0 R >> >>",
            "6 0 obj\n<< /Type /ExtGState /ca 0 /CA 0 >>\nendobj");
#if PDF_PERFORMANCE_EVIDENCE
        var timer = System.Diagnostics.Stopwatch.StartNew();
#endif
        int vectorPrimitiveCount = PdfDocumentReadResult.Load(source).Pages[0].VectorPrimitiveCount;
#if PDF_PERFORMANCE_EVIDENCE
        timer.Stop();
#endif

        Assert.Equal(0, vectorPrimitiveCount);
#if PDF_PERFORMANCE_EVIDENCE
        Assert.True(
            timer.Elapsed < TimeSpan.FromSeconds(5),
            "Repeated transparent-pattern visibility exceeded the bounded contract: " +
            timer.Elapsed +
            ".");
#endif
    }

    [Fact]
#if PDF_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void VectorVisibility_RepeatedFormsReuseInheritedPatternResource() {
        const int elementCount = 2048;
        const int invocationCount = 2048;
        var patternContent = new System.Text.StringBuilder(elementCount * 24);
        patternContent.Append("/GS1 gs\n1 0 0 rg\n");
        for (int i = 0; i < elementCount; i++) {
            patternContent.Append("0 0 10 10 re\nf\n");
        }

        var pageContent = new System.Text.StringBuilder(invocationCount * 8);
        for (int i = 0; i < invocationCount; i++) {
            pageContent.Append("/F1 Do\n");
        }

        const string formContent = "/Pattern cs\n/P1 scn\n0 0 1 1 re\nf";
        string patternObject = BuildTilingPatternObject(
            patternContent.ToString(),
            "<< /ExtGState << /GS1 6 0 R >> >>");
        string formObject =
            "7 0 obj\n" +
            "<< /Type /XObject /Subtype /Form /BBox [0 0 1 1] " +
            $"/Length {System.Text.Encoding.ASCII.GetByteCount(formContent)} >>\n" +
            "stream\n" +
            formContent +
            "\nendstream\nendobj";
        byte[] source = BuildSingleStreamPdf(
            pageContent.ToString(),
            "<< /Pattern << /P1 5 0 R >> /XObject << /F1 7 0 R >> >>",
            patternObject,
            "6 0 obj\n<< /Type /ExtGState /ca 0 /CA 0 >>\nendobj",
            formObject);
#if PDF_PERFORMANCE_EVIDENCE
        var timer = System.Diagnostics.Stopwatch.StartNew();
#endif
        int vectorPrimitiveCount = PdfDocumentReadResult.Load(source).Pages[0].VectorPrimitiveCount;
#if PDF_PERFORMANCE_EVIDENCE
        timer.Stop();
#endif

        Assert.Equal(0, vectorPrimitiveCount);
#if PDF_PERFORMANCE_EVIDENCE
        // Allow shared CI scheduling and first-use JIT variance while still
        // catching unbounded repeated form/pattern expansion.
        Assert.True(
            timer.Elapsed < TimeSpan.FromSeconds(15),
            "Repeated inherited-pattern form parsing exceeded the bounded contract: " +
            timer.Elapsed +
            ".");
#endif
    }

    [Fact]
#if PDF_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void VectorVisibility_ReusedAuthoredClipStaysBoundedAndConservative() {
        const int contourCount = 2048;
        const int primitiveCount = 256;
        var content = new System.Text.StringBuilder((contourCount + primitiveCount) * 32);
        for (int i = 0; i < contourCount; i++) {
            content.Append("0 0 240 200 re\n");
        }
        content.Append("W n\n1 0 0 rg\n");
        for (int i = 0; i < primitiveCount; i++) {
            content.Append(i % 200)
                .Append(' ')
                .Append((i / 200) * 10)
                .Append(" 1 1 re\nf\n");
        }

        byte[] source = BuildSingleStreamPdf(content.ToString());
#if PDF_PERFORMANCE_EVIDENCE
        var timer = System.Diagnostics.Stopwatch.StartNew();
#endif
        int vectorPrimitiveCount = PdfDocumentReadResult.Load(source).Pages[0].VectorPrimitiveCount;
#if PDF_PERFORMANCE_EVIDENCE
        timer.Stop();
#endif

        Assert.Equal(primitiveCount, vectorPrimitiveCount);
#if PDF_PERFORMANCE_EVIDENCE
        Assert.True(
            timer.Elapsed < TimeSpan.FromSeconds(5),
            "Repeated authored-clip visibility exceeded the bounded contract: " +
            timer.Elapsed +
            ".");
#endif
    }

    [Fact]
#if PDF_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
#endif
    public void VectorVisibility_ComplexDisjointPathsStayBoundedAndConservative() {
        const int contourCount = 511;
        var content = new System.Text.StringBuilder(contourCount * 80);
        for (int i = 0; i < contourCount; i++) {
            content.Append("0 0 m\n80 0 l\n0 80 l\nh\n");
        }
        content.Append("W* n\n1 0 0 rg\n");
        for (int i = 0; i < contourCount; i++) {
            content.Append("100 100 m\n20 100 l\n100 20 l\nh\n");
        }
        content.Append('f');

        byte[] source = BuildSingleStreamPdf(content.ToString());
#if PDF_PERFORMANCE_EVIDENCE
        var timer = System.Diagnostics.Stopwatch.StartNew();
#endif
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(source);
        int vectorPrimitiveCount = logical.Pages[0].VectorPrimitiveCount;
#if PDF_PERFORMANCE_EVIDENCE
        timer.Stop();
#endif

        Assert.Equal(1, vectorPrimitiveCount);
#if PDF_PERFORMANCE_EVIDENCE
        Assert.True(
            timer.Elapsed < TimeSpan.FromSeconds(5),
            "Complex visibility analysis exceeded the bounded contract: " + timer.Elapsed + ".");
#endif
    }

    private static PdfDocument CreateSourceDocument() {
        return PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Non-seekable table export proof"));
    }

    private static byte[] BuildPatternWithClippedForm(bool hiddenByClip) {
        const string patternContent = "/F1 Do";
        string formContent = hiddenByClip
            ? "0 0 2 2 re W n\n1 0 0 rg\n5 5 2 2 re\nf"
            : "0 0 2 2 re W n\n1 0 0 rg\n0.5 0.5 1 1 re\nf";
        return BuildSingleStreamPdf(
            "/Pattern cs\n/P1 scn\n40 40 40 40 re\nf",
            "<< /Pattern << /P1 5 0 R >> >>",
            $"5 0 obj\n<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 10 10] /XStep 10 /YStep 10 /Resources << /XObject << /F1 6 0 R >> >> /Length {System.Text.Encoding.ASCII.GetByteCount(patternContent)} >>\nstream\n{patternContent}\nendstream\nendobj",
            $"6 0 obj\n<< /Type /XObject /Subtype /Form /BBox [0 0 10 10] /Resources << >> /Length {System.Text.Encoding.ASCII.GetByteCount(formContent)} >>\nstream\n{formContent}\nendstream\nendobj");
    }

    private static byte[] BuildTilingPatternPdf(
        string pagePaintContent,
        string patternContent,
        string patternResources = "<< >>",
        params string[] additionalObjects) {
        pagePaintContent = pagePaintContent.TrimEnd('\r', '\n');
        patternContent = patternContent.TrimEnd('\r', '\n');
        string pageContent = "/Pattern cs\n/P1 scn\n" + pagePaintContent;
        string patternObject = BuildTilingPatternObject(patternContent, patternResources);
        return BuildSingleStreamPdf(
            pageContent,
            "<< /Pattern << /P1 5 0 R >> >>",
            new[] { patternObject }.Concat(additionalObjects).ToArray());
    }

    private static string BuildTilingPatternObject(
        string patternContent,
        string patternResources) {
        patternContent = patternContent.TrimEnd('\r', '\n');
        return
            "5 0 obj\n" +
            "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 " +
            "/BBox [0 0 10 10] /XStep 10 /YStep 10 " +
            $"/Resources {patternResources} " +
            $"/Length {System.Text.Encoding.ASCII.GetByteCount(patternContent)} >>\n" +
            "stream\n" +
            patternContent +
            "\nendstream\nendobj";
    }

    private static byte[] BuildSingleStreamPdf(
        string streamContent,
        string resources = "<< >>",
        params string[] extraObjects) {
        streamContent = streamContent.TrimEnd('\r', '\n');
        int streamLength = System.Text.Encoding.ASCII.GetByteCount(streamContent);
        string[] objects = {
            "%PDF-1.4",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>",
            "endobj",
            "3 0 obj",
            $"<< /Type /Page /Parent 2 0 R /Resources {resources} /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            $"<< /Length {streamLength} >>",
            "stream",
            streamContent,
            "endstream",
            "endobj"
        };
        string pdf = string.Join(
            "\n",
            objects.Concat(extraObjects).Concat(new[] {
                "trailer",
                "<< /Root 1 0 R >>",
                "%%EOF"
            })) + "\n";
        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildHiddenOptionalContentPdf(string streamContent) {
        streamContent = streamContent.TrimEnd('\r', '\n');
        int streamLength = System.Text.Encoding.ASCII.GetByteCount(streamContent);
        string pdf = string.Join("\n", new[] {
            "%PDF-1.4",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [5 0 R] /D << /BaseState /ON /OFF [5 0 R] >> >> >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] /MediaBox [0 0 240 200] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /Resources << /Properties << /Outer 5 0 R >> >> /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            $"<< /Length {streamLength} >>",
            "stream",
            streamContent,
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /Type /OCG /Name (Outer) >>",
            "endobj",
            "trailer",
            "<< /Root 1 0 R >>",
            "%%EOF"
        }) + "\n";
        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    private static byte[] BuildDocumentLevelFormPdf(bool useXfa, bool unplacedWidget = false, bool twoPages = false, bool mixedWidgets = false) {
        string acroForm = useXfa
            ? "<< /Fields [] /XFA (unsupported-packet) >>"
            : "<< /Fields [6 0 R] >>";
        string field = useXfa
            ? string.Empty
            : "6 0 obj\n<< /FT /Tx /T (InvoiceReference) /V (INV-1001)" +
              (mixedWidgets ? " /Kids [7 0 R 10 0 R]" : unplacedWidget ? " /Kids [7 0 R]" : string.Empty) + " >>\nendobj\n";
        string widget = mixedWidgets
            ? "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /P 3 0 R /Rect [20 20 120 40] >>\nendobj\n" +
              "10 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 50 120 70] >>\nendobj\n"
            : unplacedWidget
            ? "7 0 obj\n<< /Type /Annot /Subtype /Widget /Parent 6 0 R /Rect [20 20 120 40] >>\nendobj\n"
            : string.Empty;
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R /AcroForm 5 0 R >>",
            "endobj",
            "2 0 obj",
            twoPages
                ? "<< /Type /Pages /Count 2 /Kids [3 0 R 8 0 R] >>"
                : "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            mixedWidgets
                ? "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 200] /Contents 4 0 R /Annots [7 0 R] >>"
                : "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 200] /Contents 4 0 R >>",
            "endobj",
            "4 0 obj",
            "<< /Length 0 >>",
            "stream",
            string.Empty,
            "endstream",
            "endobj",
            "5 0 obj",
            acroForm,
            "endobj",
            field,
            widget,
            twoPages
                ? "8 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 240 200] /Contents 9 0 R >>\nendobj\n9 0 obj\n<< /Length 0 >>\nstream\n\nendstream\nendobj"
                : string.Empty,
            "trailer",
            "<< /Root 1 0 R >>",
            "%%EOF"
        }) + "\n";
        return System.Text.Encoding.ASCII.GetBytes(pdf);
    }

    private sealed class NonSeekableWriteStream : Stream {
        private readonly MemoryStream _inner = new MemoryStream();

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public byte[] ToArray() => _inner.ToArray();
        public override void Flush() => _inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);

        protected override void Dispose(bool disposing) {
            if (disposing) _inner.Dispose();
            base.Dispose(disposing);
        }
    }
}

[CollectionDefinition(Name, DisableParallelization = true)]
public sealed class PdfAnalysisPerformanceCollection {
    public const string Name = "PDF analysis performance contracts";
}
