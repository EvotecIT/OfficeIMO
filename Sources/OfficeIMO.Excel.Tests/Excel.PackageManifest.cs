using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelPackageManifestTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Promoted_macro_workbook_manifest_matches_the_actual_main_part(bool legacySource) {
        using var document = legacySource
            ? ExcelDocument.Load(Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "LegacyXlsCorpus", "openpreserve-format-corpus", "valid.xls"))
            : ExcelDocument.Create();
        if (!legacySource) document.AddSheet("Data").Cell(1, 1).Value("Preserved");
        var project = OfficeVbaProject.Create(); project.AddModule("Notes", "' Inert manifest regression fixture\r\n");
        document.VbaProject(project);
        using var output = new MemoryStream();
        document.Save(output, new ExcelSaveOptions { DisableFastPackageWriter = true, LossPolicy = OfficeConversionLossPolicy.Allow });
        Assert.False(OfficeIMO.Excel.Utilities.ExcelPackageUtilities.NormalizeContentTypes(output, leaveOpen: true));
        using (var archive = new ZipArchive(output, ZipArchiveMode.Read, leaveOpen: true)) {
            XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
            XNamespace contentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
            using var relsStream = archive.GetEntry("_rels/.rels")!.Open();
            string target = XDocument.Load(relsStream).Root!.Elements(relationships + "Relationship")
                .Single(item => ((string?)item.Attribute("Type"))?.EndsWith("/officeDocument", StringComparison.Ordinal) == true).Attribute("Target")!.Value;
            target = "/" + target.TrimStart('/');
            using var typesStream = archive.GetEntry("[Content_Types].xml")!.Open();
            var types = XDocument.Load(typesStream);
            var workbook = types.Root!.Elements(contentTypes + "Override").SingleOrDefault(item => (string?)item.Attribute("PartName") == target);
            Assert.NotNull(workbook);
            Assert.Equal("application/vnd.ms-excel.sheet.macroEnabled.main+xml", (string?)workbook!.Attribute("ContentType"));
            foreach (var part in types.Root.Elements(contentTypes + "Override")) Assert.NotNull(archive.GetEntry(part.Attribute("PartName")!.Value.TrimStart('/')));
        }
        output.Position = 0; using var saved = ExcelDocument.Load(output);
        Assert.True(saved.HasMacros); Assert.Single(saved.ReadVbaProject()!.Modules);
    }
    [Fact]
    public void Template_copy_updates_the_relocated_main_part_without_losing_the_project() {
        using var document = ExcelDocument.Create(); document.AddSheet("Data").Cell(1, 1).Value("Template value");
        var project = OfficeVbaProject.Create(); project.AddModule("Notes", "' Inert template fixture\r\n"); document.VbaProject(project);
        using var source = new MemoryStream(); document.Save(source, new ExcelSaveOptions { DisableFastPackageWriter = true });
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-Manifest-" + Guid.NewGuid().ToString("N") + ".xltm");
        try {
            ExcelDocument.CopyPackage(source, path);
            using var copy = ExcelDocument.Load(path);
            Assert.Equal(DocumentFormat.OpenXml.SpreadsheetDocumentType.MacroEnabledTemplate, copy.SdkSnapshot().DocumentType);
            Assert.Equal("Template value", copy.Sheets[0].Cell(1, 1).GetValue<string>());
            Assert.Single(copy.ReadVbaProject()!.Modules);
        } finally { if (File.Exists(path)) File.Delete(path); }
    }

    [Fact]
    public void Unrelated_vendor_root_relationships_do_not_interfere_with_Office_parts() {
        using var document = ExcelDocument.Create(); document.AddSheet("Data").Cell(1, 1).Value("Vendor metadata");
        using var output = new MemoryStream(); document.Save(output, new ExcelSaveOptions { DisableFastPackageWriter = true });
        using (var package = new ZipArchive(output, ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = package.GetEntry("_rels/.rels")!;
            XDocument relationships;
            using (var input = entry.Open()) relationships = XDocument.Load(input);
            XNamespace ns = "http://schemas.openxmlformats.org/package/2006/relationships";
            int index = 0;
            foreach (string suffix in new[] { "/officeDocument", "/extended-properties", "/metadata/core-properties" })
                relationships.Root!.Add(new XElement(ns + "Relationship", new XAttribute("Id", "vendor" + ++index),
                    new XAttribute("Type", "https://vendor.example/relationships" + suffix), new XAttribute("TargetMode", "External"),
                    new XAttribute("Target", "https://vendor.example/metadata")));
            entry.Delete(); using var replacement = package.CreateEntry("_rels/.rels").Open(); relationships.Save(replacement);
        }
        output.Position = 0;
        using var saved = ExcelDocument.Load(output);
        Assert.Equal("Vendor metadata", saved.Sheets[0].Cell(1, 1).GetValue<string>());
        Assert.Equal(3, saved.SdkSnapshot().ExternalRelationships.Count());
        output.Position = 0;
        Assert.False(OfficeIMO.Excel.Utilities.ExcelPackageUtilities.NormalizeContentTypes(output, leaveOpen: true));
    }

    [Fact]
    public void Reading_a_package_whose_xml_parts_inherit_the_workbook_type_saves_the_corrected_manifest() {
        // The shape some producers write: the xml default carries the workbook type, so the correction only rewrites
        // the manifest and every part keeps its content type.
        byte[] source = BuildPackageWhoseXmlPartsInheritTheWorkbookType();
        Assert.True(OfficeIMO.Excel.Utilities.ExcelPackageUtilities.TryNormalizeContentTypes(source, 0, out byte[] corrected, out bool changed));
        Assert.True(changed);

        using var document = ExcelDocument.Load(new MemoryStream(source));
        var cells = document.Sheets[0].EnumerateCells().Select(cell => (cell.Row, cell.Column, cell.Value)).ToList();
        Assert.Equal(new (int, int, object?)[] { (1, 1, 5d), (1, 2, "x"), (2, 1, 5d) }, cells);

        using var output = new MemoryStream();
        document.Save(output);
        Assert.Equal(corrected, output.ToArray());
    }

    [Fact]
    public void Editing_a_property_of_a_package_whose_xml_parts_inherit_the_workbook_type_saves_the_corrected_manifest() {
        byte[] source = BuildPackageWhoseXmlPartsInheritTheWorkbookType();
        Assert.True(OfficeIMO.Excel.Utilities.ExcelPackageUtilities.TryNormalizeContentTypes(source, 0, out byte[] corrected, out _));

        using var document = ExcelDocument.Load(new MemoryStream(source));
        document.Properties.Title = "Edited";
        using var output = new MemoryStream();
        document.Save(output);

        // The edit adds the core-properties part, so the saved manifest is the corrected one plus that part's override.
        var expected = ManifestEntries(corrected);
        var actual = ManifestEntries(output.ToArray());
        Assert.Subset(actual, expected);
        Assert.Contains(actual, entry => entry.StartsWith("Override /docProps/core.xml=", StringComparison.Ordinal));
        output.Position = 0;
        using var saved = ExcelDocument.Load(output);
        Assert.Equal("Edited", saved.Properties.Title);
        Assert.Equal("x", saved.Sheets[0].Cell(1, 2).GetValue<string>());
    }

    private static byte[] BuildPackageWhoseXmlPartsInheritTheWorkbookType() {
        const string spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        return BuildPackage(
            ("[Content_Types].xml", "<?xml version=\"1.0\" encoding=\"utf-8\"?><Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\" />"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\" />"
                + "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\" /></Types>"),
            ("_rels/.rels", $"<?xml version=\"1.0\" encoding=\"utf-8\"?><Relationships xmlns=\"{relationships}\">"
                + "<Relationship Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"/xl/workbook.xml\" Id=\"R1\" /></Relationships>"),
            ("xl/workbook.xml", $"<?xml version=\"1.0\" encoding=\"utf-8\"?><workbook xmlns=\"{spreadsheet}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
                + "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"R1\" /></sheets></workbook>"),
            ("xl/_rels/workbook.xml.rels", $"<?xml version=\"1.0\" encoding=\"utf-8\"?><Relationships xmlns=\"{relationships}\">"
                + "<Relationship Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"/xl/worksheets/sheet1.xml\" Id=\"R1\" /></Relationships>"),
            ("xl/worksheets/sheet1.xml", $"<?xml version=\"1.0\" encoding=\"utf-8\"?><worksheet xmlns=\"{spreadsheet}\"><dimension ref=\"A1:B2\" /><sheetData>"
                + "<row r=\"1\"><c r=\"A1\"><v>5</v></c><c r=\"B1\" t=\"inlineStr\"><is><t>x</t></is></c></row>"
                + "<row r=\"2\"><c r=\"A2\"><v>5</v></c></row></sheetData></worksheet>"));
    }

    private static HashSet<string> ManifestEntries(byte[] package) {
        var types = XDocument.Load(new MemoryStream(ReadEntry(package, "[Content_Types].xml"))).Root!;
        var entries = new HashSet<string>(StringComparer.Ordinal);
        foreach (var element in types.Elements()) {
            string key = (string?)element.Attribute("Extension") ?? (string?)element.Attribute("PartName") ?? string.Empty;
            entries.Add($"{element.Name.LocalName} {key}={(string?)element.Attribute("ContentType")}");
        }
        return entries;
    }

    private static byte[] ReadEntry(byte[] package, string name) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using var input = archive.GetEntry(name)!.Open();
        using var output = new MemoryStream();
        input.CopyTo(output);
        return output.ToArray();
    }

    private static byte[] BuildPackage(params (string Name, string Xml)[] parts) {
        using var output = new MemoryStream();
        using (var archive = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true)) {
            foreach (var (name, xml) in parts) {
                using var writer = new StreamWriter(archive.CreateEntry(name).Open(), new System.Text.UTF8Encoding(false));
                writer.Write(xml);
            }
        }
        return output.ToArray();
    }
}
