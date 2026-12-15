using OfficeIMO.Pdf.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void PdfTables_SaveAsWord_ImportsDetectedTablesAsWordTables() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .Table(new[] {
                new[] { "Code", "Name", "Qty" },
                new[] { "A-100", "Alpha", "2" },
                new[] { "B-200", "Beta", "14" }
            }, style: new PdfCore.PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(70), global::OfficeIMO.OfficeLength.Points(170), global::OfficeIMO.OfficeLength.Points(60) },
                HeaderRowCount = 1,
                HeaderFill = null,
                BandedRowFill = null,
                FooterFill = null,
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4),
                CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .ToBytes();

        using var document = new MemoryStream();
        PdfWordConversionResult result = LoadTables(pdf).ConvertToWordWithEvidence(PdfWordExportOptions.CreateTablesOnly());
        using (result.Value) {
            result.Value.Save(document);
        }
        Assert.True(result.Report.HasLoss);
        Assert.Contains(result.Report.Warnings, warning =>
            warning.Code == "pdf-editable-layout-reconstructed" &&
            warning.LossKind == OfficeConversionLossKind.Approximation);
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());

        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToArray()), false);
        Assert.Empty(new OpenXmlValidator().Validate(package).ToList());

        Body body = GetBody(package);
        Table table = Assert.Single(body.Descendants<Table>());
        List<TableRow> rows = table.Elements<TableRow>().ToList();
        Assert.Equal(3, rows.Count);
        Assert.NotNull(rows[0].TableRowProperties?.GetFirstChild<TableHeader>());
        Assert.Equal(new[] { "Code", "Name", "Qty" }, ReadRowText(rows[0]));
        Assert.Equal(new[] { "A-100", "Alpha", "2" }, ReadRowText(rows[1]));
        Assert.Equal(new[] { "B-200", "Beta", "14" }, ReadRowText(rows[2]));
        Assert.Equal(JustificationValues.Right, ReadCellAlignment(rows[0], 2));
        Assert.Null(ReadCellAlignment(rows[1], 1));
        Assert.Equal(JustificationValues.Right, ReadCellAlignment(rows[1], 2));
        Assert.Equal(JustificationValues.Right, ReadCellAlignment(rows[2], 2));
    }

    [Fact]
    public void PdfTables_SaveAsWord_AppliesRowCapsAndKeepsDocumentValidWhenEmpty() {
        byte[] pdf = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions {
                PageSetup = {
                    Size = new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Points(420), global::OfficeIMO.OfficeLength.Points(360)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                },
                DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10)
            })
            .KeyValueTable(new[] {
                PdfCore.PdfKeyValueRow.Text("InvoiceId", "INV-001"),
                PdfCore.PdfKeyValueRow.Text("Customer", "Evotec"),
                PdfCore.PdfKeyValueRow.Text("Due", "2026-06-30")
            }, style: new PdfCore.PdfTableStyle {
                ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(120), global::OfficeIMO.OfficeLength.Points(170) },
                CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
                CellPaddingTop = global::OfficeIMO.OfficeLength.Points(4),
                CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(4)
            })
            .PageBreak()
            .Paragraph(p => p.AddText("No table on this page."))
            .ToBytes();

        using var document = new MemoryStream();
        PdfWordExportOptions tablesOnly = PdfWordExportOptions.CreateTablesOnly();
        tablesOnly.MaxTableRows = 2;
        PdfWordConversionResult result = LoadTables(pdf, PdfCore.PdfPageRange.From(1, 1)).ConvertToWordWithEvidence(tablesOnly);
        using (result.Value) {
            result.Value.Save(document);
        }
        Assert.True(result.Report.HasLoss);
        Assert.Contains(result.Report.Warnings, warning => warning.Code == "pdf-table-truncated");
        Assert.ThrowsAny<OfficeConversionException>(() => result.Report.ThrowIfLoss());

        using (WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToArray()), false)) {
            Assert.Empty(new OpenXmlValidator().Validate(package).ToList());
            Table table = Assert.Single(GetBody(package).Descendants<Table>());
            List<TableRow> rows = table.Elements<TableRow>().ToList();
            Assert.Equal(2, rows.Count);
            Assert.Equal(new[] { "InvoiceId", "INV-001" }, ReadRowText(rows[0]));
            Assert.Equal(new[] { "Customer", "Evotec" }, ReadRowText(rows[1]));
        }

        using var emptyDocument = new MemoryStream();
        PdfWordExportOptions emptyOptions = PdfWordExportOptions.CreateTablesOnly();
        emptyOptions.EmptyDocumentMessage = "Nothing tabular was detected.";
        PdfWordConversionResult emptyResult = LoadTables(pdf, PdfCore.PdfPageRange.From(2, 2)).ConvertToWordWithEvidence(emptyOptions);
        using (emptyResult.Value) {
            emptyResult.Value.Save(emptyDocument);
        }
        Assert.True(emptyResult.Report.HasLoss);
        Assert.Contains(emptyResult.Report.Warnings, warning =>
            warning.Code == "pdf-text-content-not-imported" &&
            warning.LossKind == OfficeConversionLossKind.Omission);
        using WordprocessingDocument emptyPackage = WordprocessingDocument.Open(new MemoryStream(emptyDocument.ToArray()), false);
        Assert.Empty(new OpenXmlValidator().Validate(emptyPackage).ToList());
        Body emptyBody = GetBody(emptyPackage);
        Assert.Empty(emptyBody.Descendants<Table>());
        Assert.Contains(emptyBody.Descendants<Text>(), text => text.Text == "Nothing tabular was detected.");
    }

    private static PdfCore.PdfDocumentReadResult LoadTables(byte[] pdf, params PdfCore.PdfPageRange[] ranges) {
        var layout = new PdfCore.PdfTextLayoutOptions { ForceSingleColumn = true };
        return ranges.Length == 0
            ? PdfCore.PdfDocumentReadResult.Load(pdf, layout)
            : PdfCore.PdfDocumentReadResult.LoadPageRanges(pdf, layout, ranges);
    }

    private static Body GetBody(WordprocessingDocument package) {
        return package.MainDocumentPart?.Document?.Body
            ?? throw new InvalidOperationException("The saved document body is missing.");
    }

    private static string[] ReadRowText(TableRow row) {
        return row.Elements<TableCell>()
            .Select(cell => string.Concat(cell.Descendants<Text>().Select(text => text.Text ?? string.Empty)))
            .ToArray();
    }

    private static JustificationValues? ReadCellAlignment(TableRow row, int columnIndex) {
        return row.Elements<TableCell>()
            .ElementAt(columnIndex)
            .Elements<Paragraph>()
            .FirstOrDefault()?
            .ParagraphProperties?
            .Justification?
            .Val?
            .Value;
    }
}
