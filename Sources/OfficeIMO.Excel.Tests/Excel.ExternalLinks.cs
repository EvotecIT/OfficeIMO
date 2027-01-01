using System.IO.Compression;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static MemoryStream ExcelExternalLinksFixture() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "ExcelPreservationCorpus", "external-links-excel-mac.xlsx");
        var stream = new MemoryStream();
        byte[] bytes = File.ReadAllBytes(path);
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        return stream;
    }

    // The Open XML SDK validator is the independent schema oracle for saved packages. It checks Strict parts against
    // the Transitional schema, where DrawingML percentages are integers, so for Strict packages it skips the "n%"
    // values Excel itself writes there.
    private static void AssertPackageValidBySdk(MemoryStream package, bool strict = false) {
        using var document = SpreadsheetDocument.Open(new MemoryStream(package.ToArray()), false);
        ValidationErrorInfo[] errors = new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document)
            .Where(error => !strict || !error.Description.Contains("%' is not a valid 'Int32' value", StringComparison.Ordinal))
            .ToArray();
        Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors.Select(error => error.Part?.Uri + " " + error.Path?.XPath + ": " + error.Description)));
    }

    [Fact]
    public void ExternalLinksReadExcelForMacTargetsSheetsAndCachedValues() {
        using MemoryStream stream = ExcelExternalLinksFixture();
        using var document = ExcelDocument.Load(stream);

        IReadOnlyList<ExcelExternalLink> links = document.ExternalLinks;

        Assert.Equal(2, links.Count);
        ExcelExternalLink prices = links[0];
        Assert.Equal(1, prices.Index);
        Assert.Equal(ExcelExternalLinkKind.Workbook, prices.Kind);
        Assert.Equal("LinkSource.xlsx", prices.Target);
        Assert.Equal(new[] { "Prices" }, prices.SheetNames);
        Assert.Equal(new object?[] { "Apple", 1.25, 2.5 }, prices.CachedValues.Select(cell => cell.Value));
        Assert.Equal(new[] { "A1", "B1", "B2" }, prices.CachedValues.Select(cell => cell.Reference));
        Assert.All(prices.CachedValues, cell => Assert.Equal("Prices", cell.SheetName));

        ExcelExternalLink rates = links[1];
        Assert.Equal(2, rates.Index);
        Assert.Equal("LinkRates.xlsx", rates.Target);
        ExcelExternalLinkCell rate = Assert.Single(rates.CachedValues);
        Assert.Equal(("Rates", "B1", (object?)0.2), (rate.SheetName, rate.Reference, rate.Value));
    }

    [Fact]
    public void ExternalLinkUpdateRefreshesCachedValuesAndLinkedFormulaResults() {
        using MemoryStream stream = ExcelExternalLinksFixture();
        using (var source = ExcelDocument.Create()) {
            ExcelSheet prices = source.AddSheet("Prices");
            prices.Cell(1, 1).Value("Banana");
            prices.Cell(1, 2).Value(3d);
            prices.Cell(2, 2).Value(4d);

            using var document = ExcelDocument.Load(stream);
            document.ExternalLinks[0].UpdateCachedValues(source);
            document.Save();
        }

        AssertPackageValidBySdk(stream);

        stream.Position = 0;
        using (var document = ExcelDocument.Load(stream)) {
            ExcelExternalLink link = document.ExternalLinks[0];
            Assert.Equal(new object?[] { "Banana", 3d, 4d }, link.CachedValues.Select(cell => cell.Value));

            ExcelSheet report = document["Report"];
            Assert.Equal("[LinkSource.xlsx]Prices!$A$1", report.GetFormulaText(1, 1));
            Assert.True(report.TryGetCachedFormulaValue(1, 1, out string? a1));
            Assert.Equal("Banana", a1);
            Assert.True(report.TryGetCachedFormulaValue(1, 2, out string? b1));
            Assert.Equal("3", b1);
            Assert.Equal(new object?[] { 0.2 }, document.ExternalLinks[1].CachedValues.Select(cell => cell.Value));
        }

        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        string workbook = ReadZipEntryText(archive.GetEntry("xl/workbook.xml")!);
        Assert.Contains("fullCalcOnLoad=\"1\"", workbook, StringComparison.Ordinal);
    }

    [Fact]
    public void FormulasWithoutResultsReadTheValuesStoredWithTheirLinks() {
        using var source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("My Data");
        data.Cell(1, 1).Value("apple");
        data.Cell(1, 2).Value(10d);
        data.Cell(2, 1).Value("pear");
        data.Cell(2, 2).Value(20d);
        data.Cell(3, 1).Value(true);

        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("My Data");
            string[] formulas = {
                "'[Linked.xlsx]My Data'!$B$2", "SUM('[Linked.xlsx]My Data'!A1:B2)", "VLOOKUP(\"pear\",'[Linked.xlsx]My Data'!A1:B2,2,FALSE)",
                "'[Linked.xlsx]My Data'!A1&\" \"&A1", "IF('[Linked.xlsx]My Data'!A3,\"yes\",\"no\")", "SUM('[Linked.xlsx]My Data'!A:B)", "SUM('[Linked.xlsx]My Data'!B2:B3)"
            };
            for (int row = 1; row <= formulas.Length; row++) sheet.Cell(row, 1).Formula(formulas[row - 1]);
            document.ExternalLinks[0].UpdateCachedValues(source);
            sheet.ClearCachedFormulaResults();
            document.Save(stream);
        }

        stream.Position = 0;
        using var loaded = ExcelDocument.Load(stream);
        loaded.Calculate();
        // B3 is stored as empty. The link lists no cells for whole columns, so their sum stays unknown instead of being too low.
        Assert.Equal(new string?[] { "20", "30", "20", "apple 20", "yes", null, "20" }, Enumerable.Range(1, 7).Select(row =>
            loaded.Sheets[0].TryGetCachedFormulaValue(row, 1, out string? text) ? text : null));
    }

    [Fact]
    public void ExternalLinkBreakRenumbersAndGuardsChartSheetCharts() {
        using MemoryStream stream = ExcelExternalLinksFixture();
        using (var document = ExcelDocument.Load(stream)) {
            document["Report"].AddChart(OfficeChartType.ColumnClustered, "A1:B2", new ExcelChartOptions { ChartSheetName = "Linked Chart" });
            document.Save();
        }

        // Point the chart sheet's series at the second link, LinkRates.xlsx, as Excel stores it.
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            ChartPart chart = package.WorkbookPart!.ChartsheetParts.Single().DrawingsPart!.ChartParts.Single();
            chart.ChartSpace.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Values>().First()
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>().Single().Text = "[2]Rates!$B$1";
            chart.ChartSpace.Save();
        }

        using (var document = ExcelDocument.Load(stream)) {
            document.ExternalLinks[0].Break();
            ExcelExternalLink rates = Assert.Single(document.ExternalLinks);
            Assert.Throws<InvalidOperationException>(() => rates.Break());
            document.Save();
        }

        AssertPackageValidBySdk(stream);
        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false)) {
            ChartPart chart = package.WorkbookPart!.ChartsheetParts.Single().DrawingsPart!.ChartParts.Single();
            Assert.Equal("[1]Rates!$B$1", chart.ChartSpace.Descendants<DocumentFormat.OpenXml.Drawing.Charts.Values>().First()
                .Descendants<DocumentFormat.OpenXml.Drawing.Charts.Formula>().Single().Text);
        }
    }

    [Fact]
    public void ExternalLinkBreakReplacesFormulasWithValuesAndRenumbersLaterLinks() {
        using MemoryStream stream = ExcelExternalLinksFixture();
        string removedPart;
        using (var document = ExcelDocument.Load(stream)) {
            ExcelExternalLink prices = document.ExternalLinks[0];
            removedPart = prices.PartUri;
            prices.Break();

            Assert.Throws<InvalidOperationException>(() => prices.Break());
            document.Save();
        }

        AssertPackageValidBySdk(stream);

        stream.Position = 0;
        using (var document = ExcelDocument.Load(stream)) {
            ExcelExternalLink rates = Assert.Single(document.ExternalLinks);
            Assert.Equal((1, "LinkRates.xlsx"), (rates.Index, rates.Target));

            ExcelSheet report = document["Report"];
            Assert.Null(report.GetFormulaText(1, 1));
            Assert.Null(report.GetFormulaText(2, 2));
            Assert.True(report.TryGetCellText(1, 1, out string a1));
            Assert.Equal("Apple", a1);
            Assert.True(report.TryGetCellText(2, 2, out string b2));
            Assert.Equal("5", b2);
            Assert.Equal("[LinkRates.xlsx]Rates!$B$1", report.GetFormulaText(3, 2));
            Assert.Equal("B1+B3", report.GetFormulaText(4, 2));
            Assert.DoesNotContain("LinkedPear", document.GetNamedRanges().Select(range => range.Name));
        }

        stream.Position = 0;
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        Assert.Null(archive.GetEntry(removedPart.TrimStart('/')));
        Assert.DoesNotContain(removedPart, ReadZipEntryText(archive.GetEntry("[Content_Types].xml")!), StringComparison.Ordinal);
        Assert.DoesNotContain(removedPart.Substring(removedPart.LastIndexOf('/') + 1),
            ReadZipEntryText(archive.GetEntry("xl/_rels/workbook.xml.rels")!), StringComparison.Ordinal);
    }
}
