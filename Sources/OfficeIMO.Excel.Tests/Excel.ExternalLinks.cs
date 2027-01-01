using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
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
        // The link lists B3 without a value, and no cells for whole columns. Sums over them stay unknown instead of being too low.
        Assert.Equal(new string?[] { "20", "30", "20", "apple 20", "yes", null, null }, Enumerable.Range(1, 7).Select(row =>
            loaded.Sheets[0].TryGetCachedFormulaValue(row, 1, out string? text) ? text : null));
    }

    [Fact]
    public void ASheetItsLinkNeverReadStaysUnknownBesideOneItRead() {
        using var source = ExcelDocument.Create();
        source.AddSheet("Kept").Cell(1, 1).Value(10d);
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Formula("[Linked.xlsx]Kept!A1");
        sheet.Cell(2, 1).Formula("SUM([Linked.xlsx]Gone!A1:A2)");
        document.ExternalLinks[0].UpdateCachedValues(source);
        sheet.ClearCachedFormulaResults();

        document.Calculate();

        Assert.True(sheet.TryGetCachedFormulaValue(1, 1, out string? kept));
        Assert.Equal("10", kept);
        Assert.False(sheet.TryGetCachedFormulaValue(2, 1, out _));
    }

    [Fact]
    public void ACellListedAfterTheLastRefreshStaysUnknownBesideOnesItRead() {
        using var source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        data.Cell(1, 1).Value(10d);
        data.Cell(1, 2).Value(20d);
        using var document = ExcelDocument.Create();
        ExcelSheet sheet = document.AddSheet("Report");
        sheet.Cell(1, 1).Formula("[Linked.xlsx]Data!A1");
        document.ExternalLinks[0].UpdateCachedValues(source);
        sheet.Cell(2, 1).Formula("[Linked.xlsx]Data!B1*1");
        sheet.Cell(3, 1).Formula("SUM([Linked.xlsx]Data!A1:B1)");

        document.Calculate();

        Assert.Equal(new string?[] { "10", null, null }, Enumerable.Range(1, 3).Select(row =>
            sheet.TryGetCachedFormulaValue(row, 1, out string? text) ? text : null));
    }

    // Excel shows #VALUE! for these while the other workbook is closed, also when a name of this workbook stands for the range.
    [Theory]
    [InlineData("SUM(Numbers)", "30")]
    [InlineData("COUNTIF(Names,\"pear\")", null)]
    [InlineData("COUNTIF(IF(TRUE,Names),\"pear\")", null)]
    [InlineData("COUNTIFS(Names,\"pear\")", null)]
    [InlineData("{COUNTIF(IF(TRUE,Names),\"pear\")}", null)]
    [InlineData("{COUNTIF(CHOOSE({1},Names),\"pear\")}", null)]
    [InlineData("LET(items,CHOOSE({1},Names),COUNTIF(items,\"pear\"))", null)]
    [InlineData("LET(items,CHOOSE({1},Names),COUNTIF(D1:D2,\"pear\")+ROWS(items))", "3")]
    [InlineData("COUNTIF(D1:D2,INDEX(Names,2))", "1")]
    [InlineData("COUNTBLANK(Names)", null)]
    [InlineData("SUMIF(Names,\"pear\",Numbers)", null)]
    [InlineData("SUMIF(C1:C2,\">0\",Numbers)", null)]
    [InlineData("AVERAGEIF(C1:C2,\">0\",Numbers)", null)]
    [InlineData("SUMIFS(Numbers,C1:C2,\">0\")", null)]
    [InlineData("DSUM(Table,1,D1:D2)", null)]
    [InlineData("SUBTOTAL(109,Numbers)", null)]
    [InlineData("SUM(OFFSET(Numbers,0,0,1,1))", null)]
    [InlineData("SUM(INDIRECT(\"Numbers\"))", "#REF!")]
    [InlineData("RANK(10,Numbers)", null)]
    [InlineData("ISFORMULA(Names)", null)]
    [InlineData("LARGE(Numbers,1)", "20")]
    [InlineData("RANK([Linked.xlsx]Data!D1,C1:C2)", "2")]
    [InlineData("COUNTBLANK(XLOOKUP(1,C1:C2,Names))", null)]
    [InlineData("SUM(Start,Finish)", "4")]
    [InlineData("SUM(Start:Finish)", null)]
    public void FunctionsThatNeedTheOtherWorkbookDoNotReadStoredLinkValues(string formula, string? expected) {
        using var source = ExcelDocument.Create();
        ExcelSheet data = source.AddSheet("Data");
        data.Cell(1, 1).Value("apple");
        data.Cell(1, 2).Value(10d);
        data.Cell(2, 1).Value("pear");
        data.Cell(2, 2).Value(20d);
        data.Cell(1, 4).Value(1d);
        data.Cell(3, 4).Value(3d);
        using var stream = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Report");
            sheet.Cell(1, 2).Formula("SUM([Linked.xlsx]Data!A1:B2)");
            sheet.Cell(2, 2).Formula("[Linked.xlsx]Data!D1+[Linked.xlsx]Data!D3");
            sheet.Cell(1, 3).Value(1d);
            sheet.Cell(2, 3).Value(2d);
            sheet.Cell(1, 4).Value("apple");
            sheet.Cell(2, 4).Value("pear");
            document.ExternalLinks[0].UpdateCachedValues(source);
            // Added after the refresh, so the link lists D2 without a value.
            sheet.Cell(3, 2).Formula("[Linked.xlsx]Data!D2");
            if (formula[0] == '{') sheet.SetArrayFormula("A1:A1", formula.Trim('{', '}'));
            else sheet.Cell(1, 1).Formula(formula);
            document.Save(stream);
        }
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("xl/workbook.xml")!;
            XDocument workbook = XDocument.Parse(ReadZipEntryText(entry));
            XNamespace main = workbook.Root!.Name.Namespace;
            workbook.Root.Element(main + "sheets")!.ElementsAfterSelf(main + "definedNames").Remove();
            workbook.Root.Elements().Last(element => element.Name.LocalName is "sheets" or "externalReferences").AddAfterSelf(new XElement(main + "definedNames",
                new[] { ("Names", "A$1:$A$2"), ("Numbers", "B$1:$B$2"), ("Table", "A$1:$B$2"), ("Start", "D$1"), ("Finish", "D$3") }.Select(name =>
                    new XElement(main + "definedName", new XAttribute("name", name.Item1), "[1]Data!$" + name.Item2))));
            entry.Delete();
            using Stream target = archive.CreateEntry("xl/workbook.xml").Open();
            workbook.Save(target);
        }

        stream.Position = 0;
        using var loaded = ExcelDocument.Load(stream);
        loaded.Sheets[0].ClearCachedFormulaResults();
        loaded.Calculate();

        Assert.Equal(expected, loaded.Sheets[0].TryGetCachedFormulaValue(1, 1, out string? text) ? text : null);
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
