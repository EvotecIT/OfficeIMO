using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Links to other workbooks in XLSB files, read back from the saved package.</summary>
public sealed class ExcelXlsbExternalLinkTests {
    [Theory]
    [InlineData("external-link-formulas-excel-mac.xlsx")]
    [InlineData("external-links-excel-mac.xlsx")]
    public void Links_made_by_Excel_and_the_formulas_using_them_survive_xlsb(string fixture) {
        using ExcelDocument source = ExcelDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", fixture));
        string[] expected = Describe(source);
        Assert.Contains(expected, static line => line.StartsWith("cell ", StringComparison.Ordinal));

        byte[] xlsb = Save(source);
        using ExcelDocument loaded = Load(xlsb);
        Assert.Equal(expected, Describe(loaded));
        if (fixture == "external-links-excel-mac.xlsx") {
            // Excel writes the other addresses of a link without a future-record header: drive, item, absolute and relative.
            using var package = new ZipArchive(new MemoryStream(xlsb));
            using var part = new MemoryStream();
            using (Stream link = package.GetEntry("xl/externalLinks/externalLink1.bin")!.Open()) link.CopyTo(part);
            Assert.Contains("F4-27-18-00-00-00-00-00-00-00-00-04-00-00-00-72-00-49-00-64-00-32-00-00-00-00-00", BitConverter.ToString(part.ToArray()));
        }
        // The copy converted back to XLSX holds the same links.
        using ExcelDocument converted = ExcelDocument.Load(new MemoryStream(loaded.ToBytes(ExcelFileFormat.Xlsx)));
        Assert.Equal(expected, Describe(converted));
    }

    [Fact]
    public void A_name_used_beside_a_link_to_another_workbook_cannot_be_removed() {
        using ExcelDocument source = ExcelDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "external-link-formulas-excel-mac.xlsx"));
        ExcelSheet sheet = source.Sheets.First();
        source.SetNamedRange("Factor", "'" + sheet.Name + "'!$A$1", save: false);
        sheet.Cell(40, 1).Formula("[1]Sheet1!A1*Factor");
        using ExcelDocument loaded = Load(Save(source));
        Assert.True(loaded.RemoveNamedRange("Factor"));
        OfficeConversionException refusal = Assert.Throws<OfficeConversionException>(() => Save(loaded));
        Assert.Contains(refusal.Report.Diagnostics, static finding => finding.Code == "xlsb-write-defined-name" && finding.Message.Contains("Factor"));
        using ExcelDocument reported = Load(loaded.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb, LossPolicy = OfficeLossPolicy.Report }));
        Assert.NotNull(reported.GetNamedRange("Factor"));
        Assert.Contains("[1]Sheet1!A1*Factor", Stored(reported));
    }

    [Fact]
    public void Names_of_other_workbooks_and_DDE_items_survive_xlsb() {
        const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        string fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "ExcelPreservationCorpus", "external-link-formulas-excel-mac.xlsx");
        using var package = new MemoryStream();
        package.Write(File.ReadAllBytes(fixture), 0, checked((int)new FileInfo(fixture).Length));
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            Edit(archive, "xl/externalLinks/externalLink1.xml", static link => link.Replace("</sheetNames>",
                "</sheetNames><definedNames><definedName name=\"Rate\" refersTo=\"='Sheet 1'!$B5:D$2\"/><definedName name=\"Local\" refersTo=\"=Sheet1!$A$1\" sheetId=\"0\"/></definedNames>"));
            Edit(archive, "xl/externalLinks/externalLink2.xml", static _ => $"<externalLink xmlns=\"{main}\"><ddeLink ddeService=\"Feed\" ddeTopic=\"Prices\"><ddeItems>"
                + "<ddeItem name=\"EUR USD\" advise=\"1\"><values rows=\"2\"><value><val>1.25</val></value><value t=\"str\"><val>old</val></value></values></ddeItem></ddeItems></ddeLink></externalLink>");
            Edit(archive, "xl/worksheets/sheet1.xml", static sheet => Regex.Replace(Regex.Replace(sheet, "<f>[^<]*</f>(?=(?:(?!<f>).)*$)", "<f>[2]!'EUR USD'*2</f>", RegexOptions.Singleline),
                "<f>\\[1\\]Sheet1!A1</f>", "<f>SUM([1]!Rate)+[1]Sheet1!Local</f>"));
        }

        using ExcelDocument source = ExcelDocument.Load(new MemoryStream(package.ToArray()));
        string[] formulas = Stored(source);
        Assert.Contains("SUM([1]!Rate)+[1]Sheet1!Local", formulas);
        Assert.Contains("[2]!'EUR USD'*2", formulas);
        using ExcelDocument loaded = Load(Save(source));
        Assert.Equal(Describe(source), Describe(loaded));
        Assert.Equal(formulas, Stored(loaded));
        string[] Links(ExcelDocument document) {
            using var saved = new ZipArchive(new MemoryStream(document.ToBytes(ExcelFileFormat.Xlsx)));
            return saved.Entries.Where(static entry => entry.FullName.StartsWith("xl/externalLinks/externalLink", StringComparison.Ordinal)).OrderBy(static entry => entry.FullName)
                .SelectMany(entry => { using Stream part = entry.Open(); return XDocument.Load(part).Descendants().Where(static node => node.Name.LocalName is "definedName" or "ddeLink")
                    .Select(static node => new XElement(node.Name, node.Attributes().OrderBy(static attribute => attribute.Name.LocalName), node.Nodes()).ToString()).ToArray(); }).ToArray();
        }
        Assert.Equal(3, Links(source).Length);
        // The corners come back in order, each coordinate with its own $.
        Assert.Equal(Links(source).Select(static link => link.Replace("$B5:D$2", "$B$2:D5")), Links(loaded));
    }

    private static void Edit(ZipArchive archive, string name, Func<string, string> edit) {
        ZipArchiveEntry entry = archive.GetEntry(name)!;
        string text;
        using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
        entry.Delete();
        using var writer = new StreamWriter(archive.CreateEntry(name).Open());
        writer.Write(edit(text));
    }

    // Formula text as the XLSX package stores it.
    private static string[] Stored(ExcelDocument document) {
        using var package = new ZipArchive(new MemoryStream(document.ToBytes(ExcelFileFormat.Xlsx)));
        using Stream sheet = package.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        return XDocument.Load(sheet).Descendants().Where(static node => node.Name.LocalName == "f").Select(static node => node.Value).ToArray();
    }

    [Fact]
    public void Links_of_a_loaded_xlsb_can_be_added_updated_and_broken() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet report = created.AddSheet("Report");
        report.Cell(1, 1).Formula("[First.xlsx]Data!A1");
        report.Cell(2, 1).Formula("[Second.xlsx]Data!A1*2");
        using ExcelDocument document = Load(Save(created));

        // A new sheet of a known workbook, and a new workbook.
        document["Report"].Cell(3, 1).Formula("SUM('[Second.xlsx]More data'!B2:B3)");
        document["Report"].Cell(4, 1).Formula("[Third.xlsx]Data!C3");
        using (ExcelDocument second = ExcelDocument.Create()) {
            second.AddSheet("Data").Cell(1, 1).Value(21d);
            document.ExternalLinks[1].UpdateCachedValues(second);
        }
        string[] expected = Describe(document);
        byte[] added = Save(document);
        using ExcelDocument reopened = Load(added);
        Assert.Equal(expected, Describe(reopened));
        Assert.Contains(expected, static line => line.EndsWith("Second.xlsx Data!A1=21", StringComparison.Ordinal));

        reopened.ExternalLinks[0].Break();
        expected = Describe(reopened);
        byte[] broken = Save(reopened);
        using ExcelDocument final = Load(broken);
        Assert.Equal(new[] { "Second.xlsx", "Third.xlsx" }, final.ExternalLinks.Select(static link => link.Target));
        Assert.Equal(expected, Describe(final));
        Assert.Equal("[Second.xlsx]Data!A1*2", final["Report"].GetFormulaText(2, 1));
        using var package = new ZipArchive(new MemoryStream(broken));
        Assert.Equal(2, package.Entries.Count(static entry => entry.FullName.StartsWith("xl/externalLinks/externalLink", StringComparison.Ordinal)));
    }

    [Fact]
    public void A_formula_that_takes_the_number_of_a_broken_link_refers_to_the_new_one() {
        using ExcelDocument created = ExcelDocument.Create();
        ExcelSheet report = created.AddSheet("Report");
        report.Cell(1, 1).Formula("[First.xlsx]Data!A1");
        report.Cell(2, 1).Formula("[Second.xlsx]Data!A1");
        created.SetNamedFormula("Outside", "[1]Data!A1", save: false);
        using ExcelDocument document = Load(Save(created));
        document.ExternalLinks[0].Break();
        document["Report"].Cell(1, 1).Formula("[Second.xlsx]Data!A1");
        document.SetNamedFormula("Outside", "[1]Data!A1", save: false);

        using ExcelDocument saved = Load(Save(document));
        Assert.Equal(new[] { "Second.xlsx" }, saved.ExternalLinks.Select(static link => link.Target));
        Assert.Equal(new[] { "[1]Data!A1", "[1]Data!A1" }, Stored(saved));
        Assert.Equal(Describe(document), Describe(saved));
    }

    // The links with their cached values, then every formula and defined name.
    private static string[] Describe(ExcelDocument document) {
        var lines = new List<string>();
        foreach (ExcelExternalLink link in document.ExternalLinks) {
            lines.Add($"link {link.Index} {link.Kind} {link.Target} {string.Join("|", link.SheetNames)}");
            lines.AddRange(link.CachedValues.Select(cell => $"cached {link.Target} {cell.SheetName}!{cell.Reference}={cell.Value}"));
        }
        foreach (ExcelSheet sheet in document.Sheets) {
            for (int row = 1; row <= 20; row++) {
                for (int column = 1; column <= 8; column++) {
                    if (sheet.GetFormulaText(row, column) is { Length: > 0 } formula) lines.Add($"cell {sheet.Name} {row},{column} {formula}");
                }
            }
        }
        lines.AddRange(document.GetNamedRanges().Select(static name => $"name {name.Name} {name.Reference}"));
        return lines.ToArray();
    }

    private static byte[] Save(ExcelDocument document) => document.ToBytes(ExcelFileFormat.Xlsb);
    private static ExcelDocument Load(byte[] bytes) => ExcelDocument.Load(new MemoryStream(bytes));
}
