using OfficeIMO.Excel;
using OfficeIMO.Reader.Excel;
using Xunit;

namespace OfficeIMO.Reader.Tests;

public sealed class ReaderExcelSheetSelectionTests {
    [Theory]
    [InlineData("path", ReaderProjection.Full)]
    [InlineData("stream", ReaderProjection.Full)]
    [InlineData("loaded", ReaderProjection.Full)]
    [InlineData("incremental", ReaderProjection.Full)]
    [InlineData("path", ReaderProjection.TextAndMetadata)]
    [InlineData("stream", ReaderProjection.TextAndMetadata)]
    [InlineData("loaded", ReaderProjection.TextAndMetadata)]
    [InlineData("incremental", ReaderProjection.TextAndMetadata)]
    public void OneBasedSelectionAppliesAcrossEveryProjectionWithoutMutatingThePolicy(string route, ReaderProjection projection) {
        var format = new ReaderExcelOptions { SheetNumber = 2, HasHeaderRow = false };
        var reader = new OfficeDocumentReaderBuilder().AddExcelHandler(format).Build();
        string path = Path.Combine(Path.GetTempPath(), "reader-sheet-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("First").Cell(1, 1).Value("Excluded first value");
                document.AddSheet("2").Cell(1, 1).Value("Selected second value");
                document.Save(path);
            }
            var options = new ReaderOptions { Projection = projection };
            if (route == "incremental") {
                var chunks = reader.Enumerate(path, options).ToArray();
                Assert.NotEmpty(chunks);
                Assert.All(chunks, chunk => Assert.Equal("2", chunk.Location!.Sheet));
                Assert.Contains(chunks, chunk => chunk.Text!.Contains("Selected second value"));
            } else {
                OfficeDocumentReadResult result;
                if (route == "loaded") {
                    using var document = ExcelDocument.Load(path);
                    result = document.ReadDocument(path, options, format);
                    Assert.Equal(2, document.Sheets.Count);
                } else if (route == "stream") {
                    using var stream = File.OpenRead(path);
                    result = reader.ReadDocument(stream, "selection.xlsx", options);
                } else result = reader.ReadDocument(path, options);
                Assert.NotEmpty(result.Chunks);
                Assert.All(result.Chunks, chunk => Assert.Equal("2", chunk.Location!.Sheet));
                Assert.Contains(result.Chunks, chunk => chunk.Text!.Contains("Selected second value"));
                Assert.DoesNotContain(result.EnumerateBlocks(), block => block.Location?.Sheet == "First");
                Assert.All(result.Pages, page => Assert.Equal("2", page.Name));
            }
            Assert.Equal(2, format.SheetNumber);
            Assert.Null(format.SheetName);
        } finally { if (File.Exists(path)) File.Delete(path); }
    }

    [Fact]
    public void NestedSelectionPreservesTheFirstDataRowAndAllowsProjectionOverrides() {
        using var document = ExcelDocument.Create();
        var first = document.AddSheet("First");
        first.Cell(1, 1).Value("Title");
        first.Cell(2, 1).Value("Body");
        var second = document.AddSheet("Second");
        second.Cell(1, 1).Value("Outside");
        second.Cell(1, 2).Value("One");
        second.Cell(2, 2).Value("Two");
        byte[] bytes = document.ToBytes();

        var nested = new ExcelReaderOptions { SheetIndex = 1, A1Range = "B1:B2", HasHeaderRow = false };
        var format = new ReaderExcelOptions { ReadOptions = nested };
        var inherited = new OfficeDocumentReaderBuilder().AddExcelHandler(format).Build();
        format.SheetName = "First";
        format.A1Range = "A1:A2";
        format.HasHeaderRow = true;
        var overridden = new OfficeDocumentReaderBuilder().AddExcelHandler(format).Build();

        var selected = Assert.Single(inherited.ReadDocument(bytes, "book.xlsx").Chunks);
        Assert.Equal("Second", selected.Location!.Sheet);
        var data = Assert.Single(selected.Tables!);
        Assert.Equal(new[] { "One", "Two" }, data.Rows.Select(row => Assert.Single(row)));

        var other = Assert.Single(overridden.ReadDocument(bytes, "book.xlsx").Chunks);
        Assert.Equal("First", other.Location!.Sheet);
        var table = Assert.Single(other.Tables!);
        Assert.Equal("Title", Assert.Single(table.Columns));
        Assert.Equal("Body", Assert.Single(Assert.Single(table.Rows)));
    }

    [Fact]
    public void RegistrationRejectsContradictoryAndNonPositiveSelections() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeDocumentReaderBuilder().AddExcelHandler(
            new ReaderExcelOptions { ReadOptions = new ExcelReaderOptions { SheetIndex = -1 } }));
        Assert.Throws<ArgumentException>(() => new OfficeDocumentReaderBuilder().AddExcelHandler(
            new ReaderExcelOptions { ReadOptions = new ExcelReaderOptions { SheetName = "First", SheetIndex = 0 } }));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { SheetNumber = 0 }));
        Assert.Throws<ArgumentException>(() => new OfficeDocumentReaderBuilder().AddExcelHandler(new ReaderExcelOptions { SheetNumber = 1, SheetName = "Evidence" }));
    }

    [Fact]
    public void RegistrationSnapshotsSelectionAndResolvesItForEachWorkbook() {
        var format = new ReaderExcelOptions { SheetNumber = 2, HasHeaderRow = false };
        var reader = new OfficeDocumentReaderBuilder().AddExcelHandler(format).Build();
        format.SheetNumber = 1;
        foreach (string selectedName in new[] { "2", "Evidence" }) {
            using var document = ExcelDocument.Create();
            document.AddSheet("First").Cell(1, 1).Value("Excluded");
            document.AddSheet(selectedName).Cell(1, 1).Value("Selected");
            var result = reader.ReadDocument(document.ToBytes(), "source.xlsx");
            Assert.NotEmpty(result.Chunks);
            Assert.All(result.Chunks, chunk => Assert.Equal(selectedName, chunk.Location!.Sheet));
        }
    }

    [Fact]
    public void APositionOutsideTheWorkbookFailsInsteadOfReadingAllSheets() {
        using var document = ExcelDocument.Create();
        document.AddSheet("Evidence").Cell(1, 1).Value("Keep private");
        var format = new ReaderExcelOptions { SheetNumber = 2 };
        Assert.Throws<ArgumentOutOfRangeException>(() => document.ReadDocument("source.xlsx", formatOptions: format));
        Assert.Equal(2, format.SheetNumber);
    }

    [Theory]
    [InlineData("name")]
    [InlineData("number")]
    public void ASelectedSheetKeepsItsLinksFormulasAndCommentsWithoutTheOtherSheets(string selection) {
        using var document = ExcelDocument.Create();
        foreach (string name in new[] { "Other", "Evidence" }) {
            ExcelSheet sheet = document.AddSheet(name);
            sheet.Cell(1, 1).Value(1);
            sheet.Cell(2, 1).Formula("A1*2");
            sheet.SetHyperlink(3, 1, "https://example.test/" + name, display: name);
            sheet.AddComment(4, 1, name + " note");
        }
        var format = selection == "name" ? new ReaderExcelOptions { SheetName = "Evidence" } : new ReaderExcelOptions { SheetNumber = 2 };
        var reader = new OfficeDocumentReaderBuilder().AddExcelHandler(format).Build();

        OfficeDocumentReadResult result = reader.ReadDocument(document.ToBytes(), "source.xlsx",
            new ReaderOptions { Inspection = new ReaderInspectionOptions() });

        Assert.Equal("https://example.test/Evidence", Assert.Single(result.Links).Uri);
        Assert.Equal("1", Assert.Single(result.Metadata, item => item.Name == "FormulaCount").Value);
        Assert.Equal("1", Assert.Single(result.Metadata, item => item.Name == "CommentCount").Value);
        var evidence = result.Metadata.Where(item => item.Category == OfficeDocumentInspectionCategories.Formula
            || item.Category == OfficeDocumentInspectionCategories.Comment).ToArray();
        Assert.Equal(2, evidence.Length);
        Assert.All(evidence, item => Assert.Equal("Evidence", item.Location!.Sheet));
    }
}
