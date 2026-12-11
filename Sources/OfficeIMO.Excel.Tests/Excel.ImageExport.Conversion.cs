using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelImageConversionTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png, OfficeImageFormat.Png)]
    [InlineData(OfficeImageExportFormat.Svg, OfficeImageFormat.Svg)]
    [InlineData(OfficeImageExportFormat.Webp, OfficeImageFormat.Webp)]
    public async Task ImageOptions_SelectEncodingAndReturnTheSameEvidenceSynchronouslyAndAsynchronously(
        OfficeImageExportFormat encoding, OfficeImageFormat expected) {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        var document = sheet.Range("A1:B2");
        sheet.Cell(1, 1).Value("Image conversion");
        var options = new ExcelImageExportOptions { Format = encoding, Scale = .15D };
        byte[] bytes = document.ToImage(options, out var report).Bytes;
        var converted = await document.ToImageAsync(options);
        Assert.Equal(expected, OfficeImageReader.Identify(bytes).Format);
        Assert.Equal(bytes, converted.Bytes);
        Assert.Equal("Excel", report.Source);
        Assert.Equal(encoding.ToString(), report.Target);
        Assert.Equal(1, report.ItemsWritten);
        Assert.Null(report.OutputPath);
        Assert.Equal(report.Diagnostics.Select(d => (d.Code, d.Severity, d.LossKind, d.Location, d.Format)),
            converted.CreateReport().Diagnostics.Select(d => (d.Code, d.Severity, d.LossKind, d.Location, d.Format)));
        Assert.Equal(.15D, options.Scale);
    }

    [Fact]
    public async Task ImageSaving_PreservesCallerStreamAndHonorsFileConflictPolicy() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        var document = sheet.Range("A1:B2");
        sheet.Cell(1, 1).Value("Saved page");
        var options = new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png, Scale = .1D, FileConflict = OfficeFileConflictPolicy.Fail };
        using var stream = new MemoryStream();
        var report = await document.SaveAsImageAsync(stream, options);
        Assert.True(stream.CanWrite);
        Assert.Equal(OfficeImageFormat.Png, OfficeImageReader.Identify(stream.ToArray()).Format);
        Assert.Equal(1, report.ItemsWritten);
        Assert.Null(report.OutputPath);
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-ExcelImages-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try {
            string path = Path.Combine(folder, "page.png");
            File.WriteAllBytes(path, new byte[] { 1, 2, 3 });
            Assert.Throws<IOException>(() => document.SaveAsImage(path, options));
            Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(path));
            options.FileConflict = OfficeFileConflictPolicy.Replace;
            var saved = document.SaveAsImage(path, options);
            Assert.Equal(Path.GetFullPath(path), saved.OutputPath);
            Assert.Equal(OfficeImageFormat.Png, OfficeImageReader.Identify(File.ReadAllBytes(path)).Format);
        } finally {
            Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public async Task WorkbookSaving_SelectsSheetsAndHonorsConflicts() {
        using var document = ExcelDocument.Create();
        document.AddSheet("First").Cell(1, 1).Value("First");
        document.AddSheet("Hidden").Cell(1, 1).Value("Hidden");
        document.Sheets[1].Hidden(true);
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-SheetBatch-" + Guid.NewGuid().ToString("N"));
        var options = new ExcelImageExportOptions {
            PageSelector = OfficePageSelector.Parse("Hidden"), Format = OfficeImageExportFormat.Webp,
            FileConflict = OfficeFileConflictPolicy.Fail
        };
        try {
            var report = await document.SaveAsImagesAsync(folder, options);
            Assert.Equal(1, report.ItemsWritten);
            Assert.Equal(Path.GetFullPath(folder), report.OutputPath);
            string path = Assert.Single(Directory.GetFiles(folder));
            Assert.EndsWith("Hidden.webp", path, StringComparison.Ordinal);
            byte[] first = File.ReadAllBytes(path);
            Assert.Equal(OfficeImageFormat.Webp, OfficeImageReader.Identify(first).Format);
            Assert.Throws<IOException>(() => document.SaveAsImages(folder, options));
            Assert.Equal(first, File.ReadAllBytes(path));
            options.FileConflict = OfficeFileConflictPolicy.Replace;
            Assert.Equal(1, document.SaveAsImages(folder, options).ItemsWritten);
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public async Task WorksheetSaving_RetainsManualPageBreakSplits() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Data");
        for (int row = 1; row <= 4; row++) sheet.Cell(row, 1).Value("Row " + row);
        sheet.AddManualRowPageBreak(2, save: false);
        string folder = Path.Combine(Path.GetTempPath(), "OfficeIMO-PrintImages-" + Guid.NewGuid().ToString("N"));
        var options = new ExcelImageExportOptions {
            Format = OfficeImageExportFormat.Svg, Scope = ExcelImageExportScope.Range, Range = "A1:A4", PageBreaks = ExcelImageExportPageBreaks.Manual
        };
        try {
            var report = await sheet.SaveAsImagesAsync(folder, options);
            Assert.Equal(2, report.ItemsWritten);
            Assert.Equal(2, Directory.GetFiles(folder, "*.svg").Length);
            Assert.All(Directory.GetFiles(folder), path => Assert.Contains("<svg", File.ReadAllText(path), StringComparison.Ordinal));
        } finally {
            if (Directory.Exists(folder)) Directory.Delete(folder, recursive: true);
        }
    }

    [Fact]
    public async Task ImageSaving_PreCanceledOperationsLeaveStreamsUntouched() {
        using var workbook = ExcelDocument.Create();
        var sheet = workbook.AddSheet("Data");
        var document = sheet.Range("A1:B2");
        sheet.Cell(1, 1).Value("Canceled");
        using var stream = new MemoryStream();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => document.ToImage(cancellationToken: cancellation.Token).Bytes);
        Assert.ThrowsAny<OperationCanceledException>(() => document.SaveAsImage(stream, cancellationToken: cancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.SaveAsImageAsync(stream,
            cancellationToken: cancellation.Token));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => document.ToImageAsync(cancellationToken: cancellation.Token));
        Assert.Equal(0, stream.Length);
        Assert.True(stream.CanWrite);
    }

    [Theory]
    [InlineData("Summary,Data", new[] { "Summary", "Data" })]
    [InlineData("2-3", new[] { "Data", "Archive" })]
    [InlineData("all,!Archive", new[] { "Summary", "Data", "Notes" })]
    public void WorkbookImages_PageSelectorPicksWorksheetsByNameOrPosition(string selector, string[] expected) {
        using var document = ExcelDocument.Create();
        foreach (string name in new[] { "Summary", "Data", "Archive", "Notes" }) document.AddSheet(name).Cell(1, 1).Value(name);

        IReadOnlyList<OfficeImageExportResult> images = document.ToImages(new ExcelImageExportOptions {
            Format = OfficeImageExportFormat.Svg, PageSelector = OfficePageSelector.Parse(selector)
        });

        Assert.Equal(expected, images.Select(image => image.Name).ToArray());
    }

    [Fact]
    public void WorkbookImages_ParallelRenderingKeepsWorksheetOrderAndOutput() {
        using var document = ExcelDocument.Create();
        for (int index = 1; index <= 6; index++) {
            ExcelSheet sheet = document.AddSheet("Sheet" + index);
            for (int row = 1; row <= 8; row++) sheet.Cell(row, 1).Value("Row " + row + " of sheet " + index);
        }
        var options = new ExcelImageExportOptions { Format = OfficeImageExportFormat.Png };

        IReadOnlyList<OfficeImageExportResult> sequential = document.ToImages(options);
        options.MaxDegreeOfParallelism = 4;
        IReadOnlyList<OfficeImageExportResult> parallel = document.ToImages(options);

        Assert.Equal(sequential.Select(image => image.Name), parallel.Select(image => image.Name));
        Assert.All(sequential.Zip(parallel, (expected, actual) => (expected, actual)),
            pair => Assert.Equal(pair.expected.Bytes, pair.actual.Bytes));
    }

    [Fact]
    public void ImageOptions_RejectSettingsTheExportCannotHonour() {
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Data");
        sheet.Cell(1, 1).Value("Value");

        Assert.Throws<ArgumentException>(() => sheet.ToImage(new ExcelImageExportOptions { Range = "A1:B2" }));
        Assert.Throws<ArgumentException>(() => sheet.ToImage(new ExcelImageExportOptions { Scope = ExcelImageExportScope.Range }));
        Assert.Throws<ArgumentException>(() => sheet.ToImage(new ExcelImageExportOptions { PageSelector = OfficePageSelector.Parse("1") }));
        Assert.Throws<ArgumentException>(() => sheet.Range("A1:B2").ToImage(new ExcelImageExportOptions { Scope = ExcelImageExportScope.PrintArea }));
        Assert.Throws<ArgumentException>(() => sheet.Range("A1:B2").ToImage(new ExcelImageExportOptions { PageBreaks = ExcelImageExportPageBreaks.Manual }));
        Assert.Throws<ArgumentException>(() => document.ToImages(new ExcelImageExportOptions { PageSelector = OfficePageSelector.Parse("Missing") }));
    }
}
