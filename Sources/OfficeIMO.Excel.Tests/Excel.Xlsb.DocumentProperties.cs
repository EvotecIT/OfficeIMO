using System.Text;
using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Excel {
    private static readonly DateTime XlsbPropertiesCreated = new DateTime(2024, 3, 5, 6, 7, 8, DateTimeKind.Utc);

    [Theory]
    [InlineData("new")]
    [InlineData("xlsx")]
    [InlineData("xlsx-edited")]
    [InlineData("xls")]
    public void Xlsb_SaveWritesDocumentPropertiesFromEverySourceAndLoadReadsThemBack(string source) {
        string xlsbPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        string? sourcePath = source == "new" ? null : Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + (source == "xls" ? ".xls" : ".xlsx"));
        using (ExcelDocument authored = ExcelDocument.Create()) {
            authored.AddSheet("Data").CellValue(1, 1, "Alpha");
            authored.Sheets[0].CellValue(2, 1, 42d);
            SetXlsbTestProperties(authored);
            if (sourcePath == null) {
                authored.Save(xlsbPath);
            } else {
                authored.Save(sourcePath);
            }
        }

        if (sourcePath != null) {
            using ExcelDocument loaded = ExcelDocument.Load(sourcePath);
            if (source == "xlsx-edited") loaded.Properties.Keywords = "edited";
            loaded.Save(xlsbPath);
        }

        using ExcelDocument reloaded = ExcelDocument.Load(xlsbPath);
        Assert.Equal(ExcelFileFormat.Xlsb, reloaded.SourceFormat);
        Assert.Equal("Alpha", reloaded.Sheets[0].Cell(1, 1).GetValue<string>());
        Assert.Equal(42d, reloaded.Sheets[0].Cell(2, 1).GetValue<double>());
        Assert.Equal("Quarterly figures", reloaded.Properties.Title);
        Assert.Equal("Finance", reloaded.Properties.Subject);
        Assert.Equal("Report Author", reloaded.Properties.Author);
        Assert.Equal(source == "xlsx-edited" ? "edited" : "budget", reloaded.Properties.Keywords);
        Assert.Equal("Figures for the quarter", reloaded.Properties.Description);
        Assert.Equal("Report Editor", reloaded.Properties.LastModifiedBy);
        Assert.Equal("Reports", reloaded.Properties.Category);
        Assert.Equal(XlsbPropertiesCreated, reloaded.Properties.Created!.Value.ToUniversalTime());
        Assert.NotNull(reloaded.Properties.Modified);
        Assert.Equal("Example Company", reloaded.ApplicationProperties.Company);
        Assert.Equal("Example Manager", reloaded.ApplicationProperties.Manager);
        Assert.Equal("North", reloaded.CustomProperties["Region"].Text);
        Assert.Equal(7, reloaded.CustomProperties["Revision Count"].NumberInteger);
    }

    [Fact]
    public void Xlsb_OwnedProjectionPreservesFractionalCorePropertyDates() {
        DateTime created = XlsbPropertiesCreated.AddTicks(1_234_567);
        using var source = ExcelDocument.Create();
        source.AddSheet("Data").Cell(1, 1).Value(1);
        source.Properties.Created = XlsbPropertiesCreated;
        byte[] native = source.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb });
        native = PackageEntries.Modify(native, archive => {
            const string corePart = "docProps/core.xml";
            var markup = XElement.Parse(PackageEntries.ReadText(archive, corePart));
            markup.Element(XName.Get("created", "http://purl.org/dc/terms/"))!.Value = "2024-03-05T06:07:08.1234567Z";
            PackageEntries.Write(archive, corePart, markup.ToString(SaveOptions.DisableFormatting));
        });

        using var imported = ExcelDocument.Load(new MemoryStream(native));
        Assert.True(imported.IsPackageDeferred);
        byte[] projected = imported.ToBytes();
        using var reopened = ExcelDocument.Load(new MemoryStream(projected));
        Assert.Equal(created, reopened.Properties.Created!.Value.ToUniversalTime());
    }

    [Fact]
    public void Xlsb_ResaveKeepsLoadedPropertiesAndWritesPropertyEditsOnce() {
        string sourcePath = Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", "basic-values-formula.xlsb");
        string cellEditPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        string propertyEditPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        var excelCreated = new DateTime(2026, 7, 16, 7, 48, 15, DateTimeKind.Utc);
        string? excelCreator;

        using (ExcelDocument document = ExcelDocument.Load(sourcePath)) {
            excelCreator = document.Properties.Author;
            Assert.False(string.IsNullOrEmpty(excelCreator));
            Assert.Equal(excelCreated, document.Properties.Created!.Value.ToUniversalTime());
            Assert.Equal("Microsoft Macintosh Excel", document.ApplicationProperties.ApplicationName);
            document.Sheets[0].CellValue(2, 1, "Edited");
            document.Save(cellEditPath);
        }

        using (ExcelDocument document = ExcelDocument.Load(cellEditPath)) {
            Assert.Equal("Edited", document.Sheets[0].Cell(2, 1).GetValue<string>());
            Assert.Equal(excelCreator, document.Properties.Author);
            Assert.Equal(excelCreated, document.Properties.Created!.Value.ToUniversalTime());
            document.Properties.Title = "Retitled";
            document.ApplicationProperties.Company = "Example Company";
            document.CustomProperties.Set("Region", new OfficeCustomProperty("South"));
            document.Save(propertyEditPath);
        }

        using (ExcelDocument document = ExcelDocument.Load(propertyEditPath)) {
            Assert.Equal("Edited", document.Sheets[0].Cell(2, 1).GetValue<string>());
            Assert.Equal("Retitled", document.Properties.Title);
            Assert.Equal(excelCreator, document.Properties.Author);
            Assert.Equal(excelCreated, document.Properties.Created!.Value.ToUniversalTime());
            Assert.Equal("Example Company", document.ApplicationProperties.Company);
            Assert.Equal("South", document.CustomProperties["Region"].Text);
            Assert.True(document.CustomProperties.Remove("Region"));
            document.Save();
        }

        using (ExcelDocument document = ExcelDocument.Load(propertyEditPath)) {
            Assert.Empty(document.CustomProperties);
            Assert.Equal("Retitled", document.Properties.Title);
        }

        using ZipArchive archive = ZipFile.OpenRead(propertyEditPath);
        XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        XDocument rootRelationships = XDocument.Load(archive.GetEntry("_rels/.rels")!.Open());
        string[] types = rootRelationships.Root!.Elements(relationships + "Relationship")
            .Select(element => (string)element.Attribute("Type")!).ToArray();
        Assert.Single(types, type => type.EndsWith("/metadata/core-properties", StringComparison.Ordinal));
        Assert.Single(types, type => type.EndsWith("/extended-properties", StringComparison.Ordinal));
        Assert.DoesNotContain(types, type => type.EndsWith("/custom-properties", StringComparison.Ordinal));
        Assert.Null(archive.GetEntry("docProps/custom.xml"));
        string contentTypes = new StreamReader(archive.GetEntry("[Content_Types].xml")!.Open()).ReadToEnd();
        Assert.DoesNotContain("custom-properties", contentTypes, StringComparison.Ordinal);
    }

    [Fact]
    public void Xlsb_FailedSaveKeepsPropertyEditsForTheNextSave() {
        string sourcePath = XlsbExcelGeneratedPath();
        string savedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        using (ExcelDocument document = ExcelDocument.Load(sourcePath)) {
            document.Properties.Title = "Retitled";
            document.CustomProperties.Set("Region", new OfficeCustomProperty("South"));
            using (var failing = new XlsbFailingWriteStream()) {
                Assert.Throws<IOException>(() => document.Save(failing, new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            }
            document.Save(savedPath);
        }

        using ExcelDocument reloaded = ExcelDocument.Load(savedPath);
        Assert.Equal("Retitled", reloaded.Properties.Title);
        Assert.Equal("South", reloaded.CustomProperties["Region"].Text);
    }

    [Fact]
    public void Xlsb_ReadOnlyLoadReportsTheStoredModifiedTime() {
        var stored = new DateTime(2026, 7, 16, 7, 48, 15, DateTimeKind.Utc);
        string copyPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        using (ExcelDocument readOnly = ExcelDocument.Load(XlsbExcelGeneratedPath(), new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly })) {
            Assert.Equal(stored, readOnly.Properties.Modified!.Value.ToUniversalTime());
        }

        using (ExcelDocument writable = ExcelDocument.Load(XlsbExcelGeneratedPath())) {
            Assert.Equal(stored, writable.Properties.Modified!.Value.ToUniversalTime());
            writable.Save(copyPath);
        }

        using ExcelDocument copy = ExcelDocument.Load(copyPath, new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });
        Assert.Equal(stored, copy.Properties.Modified!.Value.ToUniversalTime());
    }

    [Theory]
    [InlineData("custom-root")]
    [InlineData("extended-root")]
    [InlineData("root-relationship")]
    [InlineData("core-target-workbook")]
    public void Xlsb_UnreadablePropertyMetadataIsSkippedAndTheWorkbookStillLoadsAndSaves(string damage) {
        string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        string savedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        File.WriteAllBytes(sourcePath, PackageEntries.Modify(File.ReadAllBytes(XlsbExcelGeneratedPath()), archive => {
            switch (damage) {
                case "custom-root":
                    AddCustomPropertiesPart(archive, "<unexpected xmlns=\"urn:example\"/>");
                    break;
                case "extended-root":
                    PackageEntries.Write(archive, "docProps/app.xml", "<?xml version=\"1.0\"?><unexpected xmlns=\"urn:example\"/>");
                    break;
                case "core-target-workbook":
                    // A mistyped relationship must never become the write target for the core properties.
                    archive.GetEntry("docProps/core.xml")!.Delete();
                    PackageEntries.Write(archive, "_rels/.rels", PackageEntries.ReadText(archive, "_rels/.rels").Replace(
                        "Target=\"docProps/core.xml\"", "Target=\"xl/workbook.bin\""));
                    break;
                default:
                    string relationships = PackageEntries.ReadText(archive, "_rels/.rels");
                    PackageEntries.Write(archive, "_rels/.rels", relationships.Replace("</Relationships>",
                        "<Relationship Id=\"rIdBroken\" Type=\"urn:example:broken\"/></Relationships>"));
                    break;
            }
        }));

        using (ExcelDocument document = ExcelDocument.Load(sourcePath)) {
            Assert.Contains(document.XlsbImportDiagnostics, diagnostic => diagnostic.Code == "xlsb-document-properties-skipped");
            Assert.Equal("Alpha", document.Sheets[0].Cell(2, 1).GetValue<string>());
            Assert.Empty(document.CustomProperties);
            document.Properties.Title = "Retitled";
            document.Sheets[0].CellValue(3, 1, "Edited");
            document.Save(savedPath);
        }

        using ExcelDocument reloaded = ExcelDocument.Load(savedPath);
        Assert.Equal("Edited", reloaded.Sheets[0].Cell(3, 1).GetValue<string>());
        if (damage == "root-relationship") {
            // The save keeps the package relationships as they were, so the properties stay unreadable.
            Assert.Contains(reloaded.XlsbImportDiagnostics, diagnostic => diagnostic.Code == "xlsb-document-properties-skipped");
        } else {
            Assert.Equal("Retitled", reloaded.Properties.Title);
        }
    }

    [Theory]
    [InlineData("core", "custom", false)]
    [InlineData("core", "custom", true)]
    [InlineData("extended", "custom", false)]
    [InlineData("custom", "core", false)]
    public void Xlsb_PropertyEditsNeverOverwriteOtherPropertiesAtTheirDefaultPartName(string edited, string occupant, bool backslashEntry) {
        string[] kinds = { "core", "extended", "custom" };
        string[] partNames = { "docProps/core.xml", "docProps/app.xml", "docProps/custom.xml" };
        string[] relationshipTypes = {
            "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
        };
        string[] contentTypes = {
            "application/vnd.openxmlformats-package.core-properties+xml",
            "application/vnd.openxmlformats-officedocument.extended-properties+xml",
            "application/vnd.openxmlformats-officedocument.custom-properties+xml"
        };
        int editedIndex = Array.IndexOf(kinds, edited);
        int occupantIndex = Array.IndexOf(kinds, occupant);
        string occupiedPart = partNames[editedIndex];
        string customXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" " +
            "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">" +
            "<property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Region\"><vt:lpwstr>North</vt:lpwstr></property>" +
            "</Properties>";
        string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        string savedPath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        File.WriteAllBytes(sourcePath, PackageEntries.Modify(File.ReadAllBytes(XlsbExcelGeneratedPath()), archive => {
            // Valid properties of one kind sit at another kind's default name, and that kind's
            // relationship points at them by mistake, so the reader skips it.
            string occupantXml = occupant == "custom" ? customXml : PackageEntries.ReadText(archive, partNames[occupantIndex]);
            archive.GetEntry(partNames[occupantIndex])?.Delete();
            // A ZIP entry may spell the part with a backslash; it still names the same part.
            archive.GetEntry(occupiedPart)?.Delete();
            PackageEntries.Write(archive, backslashEntry ? occupiedPart.Replace('/', '\\') : occupiedPart, occupantXml);
            XDocument relationships = XDocument.Parse(PackageEntries.ReadText(archive, "_rels/.rels"));
            XNamespace rels = "http://schemas.openxmlformats.org/package/2006/relationships";
            foreach (int index in new[] { editedIndex, occupantIndex }) {
                XElement? relationship = relationships.Root!.Elements(rels + "Relationship")
                    .FirstOrDefault(element => (string?)element.Attribute("Type") == relationshipTypes[index]);
                if (relationship == null) {
                    relationship = new XElement(rels + "Relationship", new XAttribute("Id", "rIdProperties" + index), new XAttribute("Type", relationshipTypes[index]));
                    relationships.Root.Add(relationship);
                }
                relationship.SetAttributeValue("Target", occupiedPart);
            }
            PackageEntries.Write(archive, "_rels/.rels", relationships.ToString(SaveOptions.DisableFormatting));
            XDocument types = XDocument.Parse(PackageEntries.ReadText(archive, "[Content_Types].xml"));
            XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
            types.Root!.Elements(ct + "Override")
                .Where(element => (string?)element.Attribute("PartName") == "/" + occupiedPart
                    || (string?)element.Attribute("PartName") == "/" + partNames[occupantIndex])
                .Remove();
            types.Root.Add(new XElement(ct + "Override", new XAttribute("PartName", "/" + occupiedPart), new XAttribute("ContentType", contentTypes[occupantIndex])));
            PackageEntries.Write(archive, "[Content_Types].xml", types.ToString(SaveOptions.DisableFormatting));
        }));

        string? originalCreator;
        using (ExcelDocument document = ExcelDocument.Load(sourcePath)) {
            Assert.Contains(document.XlsbImportDiagnostics, diagnostic => diagnostic.Code == "xlsb-document-properties-skipped");
            originalCreator = document.Properties.Author;
            if (occupant == "custom") Assert.Equal("North", document.CustomProperties["Region"].Text);
            switch (edited) {
                case "core": document.Properties.Title = "Retitled"; break;
                case "extended": document.ApplicationProperties.Company = "Edited Company"; break;
                default: document.CustomProperties.Set("Region", new OfficeCustomProperty("South")); break;
            }
            document.Save(savedPath);
        }

        using (ExcelDocument reloaded = ExcelDocument.Load(savedPath)) {
            Assert.DoesNotContain(reloaded.XlsbImportDiagnostics, diagnostic => diagnostic.Code == "xlsb-document-properties-skipped");
            Assert.Equal("Alpha", reloaded.Sheets[0].Cell(2, 1).GetValue<string>());
            switch (edited) {
                case "core": Assert.Equal("Retitled", reloaded.Properties.Title); break;
                case "extended": Assert.Equal("Edited Company", reloaded.ApplicationProperties.Company); break;
                default: Assert.Equal("South", reloaded.CustomProperties["Region"].Text); break;
            }
            if (occupant == "custom") Assert.Equal("North", reloaded.CustomProperties["Region"].Text);
            else Assert.Equal(originalCreator, reloaded.Properties.Author);
        }
        using ZipArchive saved = ZipFile.OpenRead(savedPath);
        Assert.Contains(occupant == "custom" ? "custom-properties" : "core-properties", PackageEntries.ReadText(saved, occupiedPart), StringComparison.Ordinal);
        Assert.Single(saved.Entries, entry => string.Equals(entry.FullName.Replace('\\', '/'), occupiedPart, StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Xlsb_RemovingTheLastCustomPropertyKeepsRootMetadata() {
        string sourcePath = Path.Combine(_directoryWithFiles, Guid.NewGuid().ToString("N") + ".xlsb");
        File.WriteAllBytes(sourcePath, PackageEntries.Modify(File.ReadAllBytes(XlsbExcelGeneratedPath()), archive =>
            AddCustomPropertiesPart(archive,
                "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\" " +
                "xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\" " +
                "xmlns:x=\"urn:example\" x:sourceId=\"7\">" +
                "<property fmtid=\"{D5CDD505-2E9C-101B-9397-08002B2CF9AE}\" pid=\"2\" name=\"Region\"><vt:lpwstr>North</vt:lpwstr></property>" +
                "</Properties>")));

        using (ExcelDocument document = ExcelDocument.Load(sourcePath)) {
            Assert.Equal("North", document.CustomProperties["Region"].Text);
            Assert.True(document.CustomProperties.Remove("Region"));
            document.Save();
        }

        using (ExcelDocument reloaded = ExcelDocument.Load(sourcePath)) {
            Assert.Empty(reloaded.CustomProperties);
        }
        using ZipArchive saved = ZipFile.OpenRead(sourcePath);
        string custom = PackageEntries.ReadText(saved, "docProps/custom.xml");
        Assert.Contains("sourceId=\"7\"", custom, StringComparison.Ordinal);
        Assert.DoesNotContain("Region", custom, StringComparison.Ordinal);
    }

    private static void AddCustomPropertiesPart(ZipArchive archive, string rootXml) {
        PackageEntries.Write(archive, "docProps/custom.xml", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + rootXml);
        PackageEntries.Write(archive, "_rels/.rels", PackageEntries.ReadText(archive, "_rels/.rels").Replace("</Relationships>",
            "<Relationship Id=\"rIdCustom\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/></Relationships>"));
        PackageEntries.Write(archive, "[Content_Types].xml", PackageEntries.ReadText(archive, "[Content_Types].xml").Replace("</Types>",
            "<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/></Types>"));
    }

    private static string XlsbExcelGeneratedPath() =>
        Path.Combine(AppContext.BaseDirectory, "Documents", "XlsbCorpus", "excel-generated", "basic-values-formula.xlsb");

    private sealed class XlsbFailingWriteStream : MemoryStream {
        public override void Write(byte[] buffer, int offset, int count) => throw new IOException("Simulated write failure.");
        public override void WriteByte(byte value) => throw new IOException("Simulated write failure.");
    }

    private static void SetXlsbTestProperties(ExcelDocument document) {
        document.Properties.Title = "Quarterly figures";
        document.Properties.Subject = "Finance";
        document.Properties.Author = "Report Author";
        document.Properties.Keywords = "budget";
        document.Properties.Description = "Figures for the quarter";
        document.Properties.LastModifiedBy = "Report Editor";
        document.Properties.Category = "Reports";
        document.Properties.Created = XlsbPropertiesCreated;
        document.ApplicationProperties.Company = "Example Company";
        document.ApplicationProperties.Manager = "Example Manager";
        document.CustomProperties.Set("Region", new OfficeCustomProperty("North"));
        document.CustomProperties.Set("Revision Count", new OfficeCustomProperty(7));
    }
}
