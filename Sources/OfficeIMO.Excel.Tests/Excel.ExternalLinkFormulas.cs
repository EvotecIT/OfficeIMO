using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;
using Sdk = DocumentFormat.OpenXml.Spreadsheet;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static readonly string[] ExternalLinkFormulas = {
        "[Book2.xlsx]Sheet1!A1",
        "SUM([Book2.xlsx]Sheet1!A1:A3)",
        "SUM('[Book2.xlsx]Sheet 1'!B2:B5)",
        "'Data/[Book2.xlsx]Sheet1'!A1*2"
    };

    private static MemoryStream ExternalLinkFormulasExcelFixture() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "ExcelPreservationCorpus", "external-link-formulas-excel-mac.xlsx");
        return new MemoryStream(File.ReadAllBytes(path));
    }

    private static MemoryStream CreateExternalLinkFormulasReport() {
        var stream = new MemoryStream();
        using (var document = ExcelDocument.Create(stream)) {
            ExcelSheet report = document.AddSheet("Report");
            for (int row = 0; row < ExternalLinkFormulas.Length; row++) report.Cell(row + 1, 1).Formula("=" + ExternalLinkFormulas[row]);
            document.SetNamedFormula("LinkedTotal", "[Book2.xlsx]Sheet1!$A$2", save: false);
            document.Save();
        }
        stream.Position = 0;
        return stream;
    }

    // The stored formulas and names, then each link's relationship target, sheet names and cached cell references, read
    // with the Open XML SDK as the independent reader.
    private static List<string> ReadExternalLinkStorage(MemoryStream package) {
        using var document = SpreadsheetDocument.Open(new MemoryStream(package.ToArray()), false);
        WorkbookPart workbook = document.WorkbookPart!;
        var storage = workbook.WorksheetParts.Single().Worksheet.Descendants<Sdk.CellFormula>().Select(formula => "f " + formula.Text).ToList();
        storage.AddRange((workbook.Workbook.DefinedNames?.Elements<Sdk.DefinedName>() ?? Enumerable.Empty<Sdk.DefinedName>()).Select(name => "name " + name.Name + " " + name.Text));
        foreach (Sdk.ExternalReference reference in workbook.Workbook.ExternalReferences!.Elements<Sdk.ExternalReference>()) {
            var part = (ExternalWorkbookPart)workbook.GetPartById(reference.Id!);
            Sdk.ExternalBook book = part.ExternalLink!.GetFirstChild<Sdk.ExternalBook>()!;
            storage.Add("link " + part.ExternalRelationships.Single(relationship => relationship.Id == book.Id!.Value).Uri.OriginalString
                + " " + string.Join("|", book.SheetNames!.Elements<Sdk.SheetName>().Select(name => name.Val!.Value)));
            foreach (Sdk.ExternalSheetData sheet in book.SheetDataSet!.Elements<Sdk.ExternalSheetData>()) {
                storage.Add("cells " + sheet.SheetId!.Value + " " + string.Join(",", sheet.Descendants<Sdk.ExternalCell>().Select(cell => cell.CellReference!.Value)));
            }
        }
        return storage;
    }

    [Fact]
    public void ExternalLinkFormulasAreStoredAsExcelForMacStoresThemAndReadBackAsWritten() {
        using MemoryStream excel = ExternalLinkFormulasExcelFixture();
        using MemoryStream authored = CreateExternalLinkFormulasReport();

        AssertPackageValidBySdk(authored);
        Assert.Equal(ReadExternalLinkStorage(excel), ReadExternalLinkStorage(authored));

        foreach (MemoryStream package in new[] { excel, authored }) {
            package.Position = 0;
            using var document = ExcelDocument.Load(package);
            ExcelSheet report = document["Report"];
            Assert.Equal(ExternalLinkFormulas, Enumerable.Range(1, ExternalLinkFormulas.Length).Select(row => report.GetFormulaText(row, 1)));
            Assert.Equal("[Book2.xlsx]Sheet1!$A$2", document.GetNamedRanges().Single(range => range.Name == "LinkedTotal").Reference);
            Assert.Equal(new[] { "Book2.xlsx", "Data/Book2.xlsx" }, document.ExternalLinks.Select(link => link.Target));
        }
    }

    [Fact]
    public void ExternalLinkFormulasTakeTheCachedValuesExcelStoresFromUpdateCachedValues() {
        using MemoryStream authored = CreateExternalLinkFormulasReport();
        using (var source = ExcelDocument.Create())
        using (var document = ExcelDocument.Load(authored)) {
            ExcelSheet first = source.AddSheet("Sheet1");
            first.Cell(1, 1).Value(10d);
            first.Cell(2, 1).Value(20d);
            first.Cell(3, 1).Value(30d);
            ExcelSheet second = source.AddSheet("Sheet 1");
            second.Cell(2, 2).Value(1d);
            second.Cell(3, 2).Value(2d);
            second.Cell(4, 2).Value("x");
            second.Cell(5, 2).Value(4d);
            document.ExternalLinks[0].UpdateCachedValues(source);
            document.Save();
        }

        using MemoryStream excel = ExternalLinkFormulasExcelFixture();
        using var expected = ExcelDocument.Load(excel);
        authored.Position = 0;
        using var actual = ExcelDocument.Load(authored);
        Assert.Equal(
            expected.ExternalLinks[0].CachedValues.Select(cell => (cell.SheetName, cell.Reference, cell.Value)),
            actual.ExternalLinks[0].CachedValues.Select(cell => (cell.SheetName, cell.Reference, cell.Value)));
        Assert.True(actual["Report"].TryGetCachedFormulaValue(1, 1, out string? a1));
        Assert.Equal("10", a1);
    }

    [Fact]
    public void ExternalLinkFormulasReuseExcelLinksAndTheSaveDropsLinksNoFormulaUses() {
        using MemoryStream stream = ExcelExternalLinksFixture();
        using (var document = ExcelDocument.Load(stream)) {
            ExcelSheet report = document["Report"];
            report.Cell(1, 3).Formula("[LinkRates.xlsx]Rates!B1*3");
            Assert.Equal(new[] { "LinkSource.xlsx", "LinkRates.xlsx" }, document.ExternalLinks.Select(link => link.Target));

            // Nothing uses LinkSource.xlsx any more once these cells and the name are gone.
            report.Cell(1, 1).Clear();
            report.Cell(1, 2).Clear();
            report.Cell(2, 2).Clear();
            Assert.True(document.RemoveNamedRange("LinkedPear", save: false));
            document.Save();
        }

        AssertPackageValidBySdk(stream);
        stream.Position = 0;
        using (var document = ExcelDocument.Load(stream)) {
            ExcelExternalLink rates = Assert.Single(document.ExternalLinks);
            Assert.Equal((1, "LinkRates.xlsx"), (rates.Index, rates.Target));
            ExcelSheet report = document["Report"];
            Assert.Equal("[LinkRates.xlsx]Rates!$B$1", report.GetFormulaText(3, 2));
            Assert.Equal("[LinkRates.xlsx]Rates!B1*3", report.GetFormulaText(1, 3));
        }

        Assert.Equal(new[] { "f [1]Rates!B1*3", "f [1]Rates!$B$1", "f B1+B3", "link LinkRates.xlsx Rates", "cells 0 B1" },
            ReadExternalLinkStorage(stream));
    }
}
