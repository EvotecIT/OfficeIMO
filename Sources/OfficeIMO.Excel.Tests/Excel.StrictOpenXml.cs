using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private const string TransitionalPrefix = "http://schemas.openxmlformats.org/";
    // VML has no Strict vocabulary; Excel keeps its relationship Transitional in Strict workbooks.
    private const string VmlDrawingRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";

    private static string ReadZipEntryText(ZipArchiveEntry entry) {
        using Stream content = entry.Open();
        using var reader = new StreamReader(content, Encoding.UTF8);
        return reader.ReadToEnd();
    }

    private static MemoryStream ExcelStrictFixture() {
        string path = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents",
            "ExcelPreservationCorpus", "strict-excel-mac.xlsx");
        var stream = new MemoryStream();
        byte[] bytes = File.ReadAllBytes(path);
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        return stream;
    }

    // Every element, attribute and relationship type outside markup compatibility and VML uses Strict names.
    private static void AssertStrictPackage(Stream package) {
        package.Position = 0;
        using var archive = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
        bool sawPercentage = false;
        foreach (ZipArchiveEntry entry in archive.Entries) {
            if (entry.FullName == "[Content_Types].xml" || entry.FullName.EndsWith(".vml", StringComparison.OrdinalIgnoreCase)) continue;
            XDocument document = XDocument.Parse(ReadZipEntryText(entry));
            if (entry.FullName.EndsWith(".rels", StringComparison.Ordinal)) {
                foreach (XElement relationship in document.Root!.Elements()) {
                    string type = (string)relationship.Attribute("Type")!;
                    if (type == VmlDrawingRelationshipType || type.StartsWith(TransitionalPrefix + "package/", StringComparison.Ordinal)) continue;
                    Assert.False(type.StartsWith(TransitionalPrefix, StringComparison.Ordinal), entry.FullName + ": " + type);
                }
                continue;
            }
            foreach (XElement element in document.Descendants()) {
                string ns = element.Name.NamespaceName;
                Assert.False(ns.StartsWith(TransitionalPrefix, StringComparison.Ordinal)
                    && !ns.StartsWith(TransitionalPrefix + "markup-compatibility", StringComparison.Ordinal)
                    && !ns.StartsWith(TransitionalPrefix + "package/", StringComparison.Ordinal), entry.FullName + ": " + element.Name);
                if (element.Name.LocalName == "lumMod" || element.Name.LocalName == "gs") {
                    string value = (string?)element.Attribute("val") ?? (string)element.Attribute("pos")!;
                    Assert.EndsWith("%", value);
                    sawPercentage = true;
                }
            }
        }
        Assert.True(sawPercentage);
        XElement workbook = XDocument.Parse(ReadZipEntryText(archive.GetEntry("xl/workbook.xml")!)).Root!;
        Assert.Equal("strict", (string?)workbook.Attribute("conformance"));
    }

    private static void AssertStrictFixtureContent(ExcelDocument document) {
        ExcelSheet sheet = document["Data"];
        Assert.True(sheet.TryGetCellText(2, 1, out string north));
        Assert.Equal("North", north);
        Assert.True(sheet.TryGetCellText(3, 2, out string south));
        Assert.Equal("80.25", south);
        Assert.Equal("SUM(B2:B4)", sheet.GetFormulaText(6, 2));
        Assert.True(sheet.TryGetCachedFormulaValue(6, 2, out string? total));
        Assert.Equal("242.75", total);
        ExcelCellStyleInfo totalStyle = sheet.Cell(6, 2).GetStyle();
        Assert.Equal((true, "FFD966", "0.00"), (totalStyle.Bold, totalStyle.FillColorHex, totalStyle.NumberFormatCode));
        Assert.True(sheet.Cell(1, 1).GetStyle().Italic);
        Assert.Equal("Sales", Assert.Single(sheet.GetTables()).DisplayName);
        Assert.Single(sheet.Charts);
        ExcelCommentInfo comment = Assert.Single(sheet.GetComments());
        Assert.Equal(("A6", "Grand total"), (comment.CellReference, comment.Text));
        Assert.Equal("Data!$B$2:$B$4", document.GetNamedRanges().Single(range => range.Name == "Revenue").Reference);
    }

    [Fact]
    public void StrictWorkbookFromExcelLoadsAndStaysStrictWhenEditedAndSaved() {
        using MemoryStream stream = ExcelStrictFixture();
        using (var document = ExcelDocument.Load(stream)) {
            AssertStrictFixtureContent(document);

            ExcelSheet added = document.AddSheet("Added");
            added.Cell(1, 1).Value("New");
            added.AddComment("A1", "Added note", author: "Reviewer");
            document.Save();
        }

        AssertStrictPackage(stream);
        AssertPackageValidBySdk(stream, strict: true);
        stream.Position = 0;
        using (var document = ExcelDocument.Load(stream)) {
            AssertStrictFixtureContent(document);
            Assert.True(document["Added"].TryGetCellText(1, 1, out string text));
            Assert.Equal("New", text);
            Assert.Equal("Added note", Assert.Single(document["Added"].GetComments()).Text);
        }
    }

    [Fact]
    public void StrictOpenXmlSaveWritesStrictPackageAndDefaultSaveStaysTransitional() {
        using var transitional = new MemoryStream();
        using var strict = new MemoryStream();
        using (var document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value("Region");
            sheet.Cell(1, 2).Value("Revenue");
            sheet.Cell(2, 1).Value("North");
            sheet.Cell(2, 2).Value(120.5);
            sheet.Cell(3, 1).Value("South");
            sheet.Cell(3, 2).Value(80.25);
            sheet.Cell(4, 1).Value("West");
            sheet.Cell(4, 2).Value(42);
            sheet.AddTable("A1:B4", hasHeaderRow: true, name: "Sales", style: ExcelTableStyle.TableStyleMedium2);
            sheet.Cell(6, 1).Value("Total");
            sheet.Cell(6, 2).Formula("SUM(B2:B4)");
            sheet.Cell(6, 2).Bold().FillColor(OfficeColor.Parse("#FFD966")).NumberFormat("0.00");
            sheet.Cell(1, 1).Italic();
            sheet.AddComment("A6", "Grand total", author: "Reviewer");
            document.SetNamedRange("Revenue", "Data!$B$2:$B$4");
            sheet.AddChart(OfficeChartType.ColumnClustered, "A1:B4");

            document.Save(transitional);
            document.Save(strict, new ExcelSaveOptions { StrictOpenXml = true });
        }

        transitional.Position = 0;
        using (var archive = new ZipArchive(transitional, ZipArchiveMode.Read, leaveOpen: true)) {
            Assert.DoesNotContain(archive.Entries, entry => ReadZipEntryText(entry).Contains("purl.oclc.org", StringComparison.Ordinal));
        }

        AssertStrictPackage(strict);
        AssertPackageValidBySdk(strict, strict: true);
        strict.Position = 0;
        using var reloaded = ExcelDocument.Load(strict);
        ExcelSheet data = reloaded["Data"];
        Assert.Equal("SUM(B2:B4)", data.GetFormulaText(6, 2));
        Assert.True(data.Cell(6, 2).GetStyle().Bold);
        Assert.Equal("Sales", Assert.Single(data.GetTables()).DisplayName);
        Assert.Single(data.Charts);
        Assert.Equal("Grand total", Assert.Single(data.GetComments()).Text);
        Assert.Contains(reloaded.GetNamedRanges(), range => range.Name == "Revenue");
    }

    [Fact]
    public void StrictSaveWithPasswordKeepsLaterSavesOfTheFileEncrypted() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-strict-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").Cell(1, 1).Value("First");
                document.Save(path, new ExcelSaveOptions { StrictOpenXml = true, Password = "Secret1" });
                document["Data"].Cell(2, 1).Value("Second");
                document.Save();
            }

            byte[] saved = File.ReadAllBytes(path);
            Assert.Equal(new byte[] { 0xD0, 0xCF, 0x11, 0xE0 }, saved.Take(4).ToArray());
            using var reloaded = ExcelDocument.Load(path, new ExcelLoadOptions { Password = "Secret1" });
            Assert.True(reloaded["Data"].TryGetCellText(2, 1, out string text));
            Assert.Equal("Second", text);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void StrictSaveToTheAssociatedFileStaysStrictWhenDisposeSavesIt() {
        string path = Path.Combine(Path.GetTempPath(), "officeimo-strict-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (var document = ExcelDocument.Create(path, new ExcelCreateOptions { PersistenceMode = OfficeDocumentPersistenceMode.SaveOnDispose })) {
                document.AddSheet("Data").Cell(1, 1).Value("First");
                document.Save(path, new ExcelSaveOptions { StrictOpenXml = true });
                document["Data"].Cell(2, 1).Value("Second");
            }

            using (var saved = new MemoryStream(File.ReadAllBytes(path))) AssertStrictPackage(saved);
            using var reloaded = ExcelDocument.Load(path);
            Assert.True(reloaded["Data"].TryGetCellText(2, 1, out string text));
            Assert.Equal("Second", text);
        } finally {
            File.Delete(path);
        }
    }
}
