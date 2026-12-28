using System.Data.Common;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    private const string PackageRelationshipsNamespace =
        "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string OfficeRelationshipsNamespace =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    [Theory]
    [InlineData("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", false)]
    [InlineData("application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml", true)]
    [InlineData("application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml", true)]
    [InlineData("application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml", true)]
    public void XlsxNativePackage_RepairsWorkbookContentTypeAndRejectsWrongPartTypes(
        string expectedContentType,
        bool rejectsPackage) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "[Content_Types].xml";
            string contentTypes = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformed = contentTypes.Replace(
                expectedContentType,
                "text/plain");
            Assert.NotEqual(contentTypes, malformed);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformed));

            if (rejectsPackage) {
                OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => {
                    using var reader = ExcelDocument.OpenReader(path);
                    while (reader.Read()) {
                        _ = reader.GetInt32(0);
                    }
                });
                Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);
                Assert.IsType<InvalidDataException>(exception.InnerException);
            } else {
                AssertCompactNumericRows(path);
            }
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("[Content_Types].xml", "<Unexpected/>")]
    [InlineData("[Content_Types].xml", "<other:Override xmlns:other=\"urn:unknown\"/>")]
    [InlineData("xl/workbook.xml", "<!--a--b-->")]
    [InlineData("xl/workbook.xml", "<!--a\u0001b-->")]
    public void GeneralPackageReaderRejectsMalformedBootstrapMarkup(string partName, string markup) {
        string path = CreateCompactFastPathWorkbook();
        try {
            if (partName == "[Content_Types].xml") {
                XDocument manifest = PackageEntries.ReadXml(path, partName);
                XElement unexpected = XElement.Parse(markup);
                if (unexpected.Name.Namespace == XNamespace.None) unexpected.Name = manifest.Root!.Name.Namespace + unexpected.Name.LocalName;
                manifest.Root!.Add(unexpected);
                ReplaceZipXml(path, partName, manifest);
            } else {
                string workbook = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, partName)).TrimStart('\uFEFF');
                int declarationEnd = workbook.StartsWith("<?xml", StringComparison.Ordinal) ? workbook.IndexOf("?>", StringComparison.Ordinal) + 2 : 0;
                PackageEntries.Replace(path, partName, Encoding.UTF8.GetBytes(workbook.Insert(declarationEnd, markup)));
            }

            var error = Assert.Throws<OfficeInvalidFileException>(() => ExcelDocumentReader.Open(path).Dispose());
            Assert.Equal(OfficeLimitOwners.Excel, error.Owner);
            Assert.IsType<System.Xml.XmlException>(error.InnerException);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void StandaloneTableReaderRepairsExtendedPropertiesContentType() {
        string path = CreateCompactFastPathWorkbook();
        try {
            using (var document = ExcelDocument.Load(path)) {
                document.Sheets[0].AddTable("A1:A3", name: "Numbers");
                document.Save();
            }
            const string contentTypes = "[Content_Types].xml";
            XDocument manifest = PackageEntries.ReadXml(path, contentTypes);
            XElement extendedProperties = Assert.Single(manifest.Root!.Elements(), item => (string?)item.Attribute("PartName") == "/docProps/app.xml");
            extendedProperties.SetAttributeValue("ContentType", "application/xml");
            ReplaceZipXml(path, contentTypes, manifest);

            using var reader = ExcelDocumentReader.Open(path);
            var table = Assert.Single(reader.GetTables());
            Assert.Equal("Numbers", table.Name);
            Assert.Equal("A1:A3", table.Range);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void XlsxNativePackage_RejectsMissingOrDuplicateRootRelationshipId(bool duplicate) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "_rels/.rels";
            XDocument relationships = PackageEntries.ReadXml(path, entryName);
            XNamespace packageRelationships = PackageRelationshipsNamespace;
            XElement workbookRelationship = relationships.Root!
                .Elements(packageRelationships + "Relationship")
                .Single(element => ((string?)element.Attribute("Type"))?.EndsWith(
                    "/officeDocument",
                    StringComparison.Ordinal) == true);
            if (duplicate) {
                relationships.Root.Add(new XElement(
                    packageRelationships + "Relationship",
                    new XAttribute("Id", (string)workbookRelationship.Attribute("Id")!),
                    new XAttribute("Type", OfficeRelationshipsNamespace + "/metadata/core-properties"),
                    new XAttribute("Target", "docProps/unused.xml")));
            } else {
                workbookRelationship.Attribute("Id")!.Remove();
            }
            ReplaceZipXml(path, entryName, relationships);

            Assert.Equal(OfficeLimitOwners.Excel, Assert.Throws<OfficeInvalidFileException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; }).Owner);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void XlsxNativePackage_RejectsMalformedUnusedContentTypeEntries(bool duplicateOverride) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "[Content_Types].xml";
            XDocument contentTypes = PackageEntries.ReadXml(path, entryName);
            XNamespace contentTypeNamespace =
                "http://schemas.openxmlformats.org/package/2006/content-types";
            if (duplicateOverride) {
                contentTypes.Root!.Add(
                    new XElement(
                        contentTypeNamespace + "Override",
                        new XAttribute("PartName", "/unused/metadata.xml"),
                        new XAttribute("ContentType", "application/x-officeimo-unused")),
                    new XElement(
                        contentTypeNamespace + "Override",
                        new XAttribute("PartName", "/unused/metadata.xml"),
                        new XAttribute("ContentType", "application/x-officeimo-duplicate")));
            } else {
                contentTypes.Root!.Add(
                    new XElement(
                        contentTypeNamespace + "Default",
                        new XAttribute("Extension", "unused"),
                        new XAttribute("ContentType", "application/x-officeimo-unused")),
                    new XElement(
                        contentTypeNamespace + "Default",
                        new XAttribute("Extension", "unused"),
                        new XAttribute("ContentType", "application/x-officeimo-duplicate")));
            }
            ReplaceZipXml(path, entryName, contentTypes);

            Assert.Throws<ArgumentException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("Default", "Extension", "unused")]
    [InlineData("Override", "PartName", "/xl/unused.xml")]
    [InlineData("Override", "ContentType", "application/xml")]
    public void GeneralPackageReaderRejectsIncompleteContentTypeDeclarations(string entry, string attribute, string value) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "[Content_Types].xml";
            XDocument contentTypes = PackageEntries.ReadXml(path, entryName);
            contentTypes.Root!.Add(new XElement(contentTypes.Root.Name.Namespace + entry, new XAttribute(attribute, value)));
            ReplaceZipXml(path, entryName, contentTypes);

            Assert.Equal(OfficeLimitOwners.Excel, Assert.Throws<OfficeInvalidFileException>(() => ExcelDocumentReader.Open(path).Dispose()).Owner);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("/unused/metadata.xml", "application/x invalid")]
    [InlineData("//unused/metadata.xml", "application/x-officeimo-unused")]
    public void XlsxNativePackage_FallsBackForMalformedUnusedContentTypeDeclaration(
        string partName,
        string contentType) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "[Content_Types].xml";
            XDocument contentTypes = PackageEntries.ReadXml(path, entryName);
            XNamespace contentTypeNamespace =
                "http://schemas.openxmlformats.org/package/2006/content-types";
            contentTypes.Root!.Add(new XElement(
                contentTypeNamespace + "Override",
                new XAttribute("PartName", partName),
                new XAttribute("ContentType", contentType)));
            ReplaceZipXml(path, entryName, contentTypes);

            Assert.Throws<XlsxTabularFastPathNotSupportedException>(() =>
                XlsxTabularWorkbook.Open(path, new ExcelReaderOptions()));
            Assert.ThrowsAny<ArgumentException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxNativePackage_ReadsWorkbookPartLargerThanSmallPartBuffer() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/workbook.xml";
            string workbook = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            int rootEnd = workbook.LastIndexOf("</", StringComparison.Ordinal);
            // Parts above 8 KB are streamed from the archive rather than buffered whole.
            string padded = workbook.Insert(rootEnd, "<!--" + new string('x', 20_000) + "-->");
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(padded));

            using XlsxTabularWorkbook native = XlsxTabularWorkbook.Open(path, new ExcelReaderOptions());
            Assert.Equal(new[] { "Data" }, XlsxTabularWorkbook.ReadSheetNames(path, new ExcelReaderOptions()));
            AssertCompactNumericRows(path);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("Data", true)]
    [InlineData("Caf\u00e9", false)]
    [InlineData("\u00c2\u00a3", false)]
    public void XlsxNativePackage_ReadsWorkbookPartDeclaringLatin1Encoding(string sheetName, bool nativePath) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/workbook.xml";
            string workbook = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName)).TrimStart('\uFEFF');
            int declarationEnd = workbook.StartsWith("<?xml", StringComparison.Ordinal) ? workbook.IndexOf("?>", StringComparison.Ordinal) + 2 : 0;
            string latin1 = "<?xml version=\"1.0\" encoding=\"ISO-8859-1\"?>"
                + workbook.Substring(declarationEnd).Replace("name=\"Data\"", $"name=\"{sheetName}\"");
            PackageEntries.Replace(path, entryName, Encoding.GetEncoding(28591).GetBytes(latin1));

            if (nativePath) {
                using XlsxTabularWorkbook native = XlsxTabularWorkbook.Open(path, new ExcelReaderOptions());
            } else {
                // A declared encoding changes what non-ASCII bytes mean, so these parts use the general reader.
                Assert.Throws<XlsxTabularFastPathNotSupportedException>(() =>
                    XlsxTabularWorkbook.Open(path, new ExcelReaderOptions()));
            }
            using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { SheetName = sheetName });
            Assert.True(reader.Read());
            Assert.Equal(42, reader.GetInt32(0));
            Assert.True(reader.Read());
            Assert.Equal(43, reader.GetInt32(0));
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxNativePackage_UsesNativePathForExplicitSheetIndex() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.XlsxNativeSheetIndex.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet first = document.AddSheet("First");
                first.Cell(1, 1).Value("Value");
                first.Cell(2, 1).Value(11);
                ExcelSheet second = document.AddSheet("Second");
                second.Cell(1, 1).Value("Value");
                second.Cell(2, 1).Value(22);
                document.Save();
            }

            using var workbook = XlsxTabularWorkbook.Open(
                path,
                new ExcelReaderOptions { SheetIndex = 1 });
            Assert.Equal(new[] { "First", "Second" }, workbook.TableNames);
            using var reader = workbook.OpenTable(
                "Second",
                hasHeaderRow: true,
                CancellationToken.None);
            Assert.True(reader.Read());
            Assert.Equal(22, reader.GetInt32(0));
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxNativePackage_PreservesPercentEncodedWorksheetPartNames() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string encodedEntryName = "xl/worksheets/sheet%201.xml";
            RewriteCompactWorksheetPart(
                path,
                encodedEntryName,
                "worksheets/sheet%201.xml",
                "/" + encodedEntryName);

            using (var workbook = XlsxTabularWorkbook.Open(path, new ExcelReaderOptions())) {
                Assert.Equal(new[] { "Data" }, workbook.TableNames);
                using var reader = workbook.OpenTable(
                    "Data",
                    hasHeaderRow: true,
                    CancellationToken.None);
                Assert.True(reader.Read());
                Assert.Equal(42, reader.GetInt32(0));
                Assert.True(reader.Read());
                Assert.Equal(43, reader.GetInt32(0));
                Assert.False(reader.Read());
            }

            Assert.Equal(new[] { "Data" }, ExcelDocument.GetSheetNames(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxNativePackage_PreservesDoubleEncodedWorksheetPartNames() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string intendedEntryName = "xl/worksheets/sheet%2520.xml";
            RewriteCompactWorksheetPart(
                path,
                intendedEntryName,
                "worksheets/sheet%2520.xml",
                "/" + intendedEntryName);

            byte[] decoy = Encoding.UTF8.GetBytes(
                Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, intendedEntryName))
                    .Replace(">42<", ">999<"));
            using (ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Update)) {
                ZipArchiveEntry entry = archive.CreateEntry(
                    "xl/worksheets/sheet%20.xml",
                    CompressionLevel.Optimal);
                using Stream output = entry.Open();
                output.Write(decoy, 0, decoy.Length);
            }

            AssertCompactNumericRows(path);
            Assert.Equal(new[] { "Data" }, ExcelDocument.GetSheetNames(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void XlsxNativePackage_RejectsAmbiguousEncodedAndDecodedZipEntries() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string decodedEntryName = "xl/worksheets/sheet 1.xml";
            const string encodedEntryName = "xl/worksheets/sheet%201.xml";
            RewriteCompactWorksheetPart(
                path,
                decodedEntryName,
                "worksheets/sheet%201.xml",
                "/" + encodedEntryName);

            byte[] worksheet = PackageEntries.ReadBytes(path, decodedEntryName);
            using (ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Update)) {
                ZipArchiveEntry entry = archive.CreateEntry(
                    encodedEntryName,
                    CompressionLevel.Optimal);
                using Stream output = entry.Open();
                output.Write(worksheet, 0, worksheet.Length);
            }

            IOException exception = Assert.ThrowsAny<IOException>(() =>
                ExcelDocument.GetSheetNames(path));
            Assert.Contains("ambiguous part name", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

#if !NETFRAMEWORK
    [Fact]
    public void XlsxNativePackage_StreamsWorksheetLargerThanIndexedBuffer() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            byte[] worksheet = PackageEntries.ReadBytes(path, entryName);
            byte[] closingTag = "</worksheet>"u8.ToArray();
            int closingTagOffset = worksheet.AsSpan().LastIndexOf(closingTag);
            Assert.True(closingTagOffset >= 0);

            using (ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Update)) {
                ZipArchiveEntry original = archive.GetEntry(entryName)!;
                original.Delete();
                ZipArchiveEntry replacement = archive.CreateEntry(entryName, CompressionLevel.Optimal);
                using Stream destination = replacement.Open();
                destination.Write(worksheet, 0, closingTagOffset);
                byte[] padding = Enumerable.Repeat((byte)' ', 64 * 1024).ToArray();
                for (int index = 0; index <= 1024; index++) {
                    destination.Write(padding, 0, padding.Length);
                }
                destination.Write(worksheet, closingTagOffset, worksheet.Length - closingTagOffset);
            }

            using XlsxTabularWorkbook workbook = XlsxTabularWorkbook.Open(path, new ExcelReaderOptions());
            using DbDataReader reader = workbook.OpenTable("Data", true, CancellationToken.None);
            Assert.True(reader.Read());
            Assert.Equal(42, reader.GetInt32(0));
            Assert.True(reader.Read());
            Assert.Equal(43, reader.GetInt32(0));
            Assert.False(reader.Read());
        } finally {
            File.Delete(path);
        }
    }
#endif

    [Theory]
    [InlineData(ExcelExecutionMode.Auto, 0)]
    [InlineData(ExcelExecutionMode.Sequential, 0)]
    [InlineData(ExcelExecutionMode.Auto, 3)]
    [InlineData(ExcelExecutionMode.Sequential, 3)]
    public void DataReaderReadsWholeWorksheetAndRejectsOneShorterThanItsDeclaredLength(ExcelExecutionMode mode, int excess) {
        const int rows = 2000;
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.CellValue(1, 1, "Number");
                for (int row = 0; row < rows; row++) sheet.CellValue(row + 2, 1, row);
                document.Save();
            }
            byte[] package = File.ReadAllBytes(path);
            AddToDeclaredWorksheetLength(package, excess);
            File.WriteAllBytes(path, package);

            var options = new ExcelReaderOptions();
            options.Execution.Mode = mode;
            int read = 0;
            void ReadAll() {
                using DbDataReader reader = ExcelDocument.OpenReader(path, options);
                while (reader.Read()) Assert.Equal(read++, Convert.ToInt32(reader.GetValue(0)));
            }

            if (excess == 0) {
                ReadAll();
                Assert.Equal(rows, read);
            } else {
                Assert.Contains("declared bytes", Assert.Throws<InvalidDataException>(ReadAll).Message, StringComparison.Ordinal);
            }
        } finally {
            File.Delete(path);
        }
    }

    /// <summary>Changes the uncompressed size of the first worksheet in both of its ZIP headers.</summary>
    private static void AddToDeclaredWorksheetLength(byte[] package, int excess) {
        byte[] name = Encoding.ASCII.GetBytes("xl/worksheets/sheet1.xml");
        int changed = 0;
        for (int offset = 0; offset <= package.Length - 46 - name.Length; offset++) {
            if (package[offset] != 'P' || package[offset + 1] != 'K') continue;
            bool central = package[offset + 2] == 1 && package[offset + 3] == 2;
            if (!central && !(package[offset + 2] == 3 && package[offset + 3] == 4)) continue;
            if (!package.AsSpan(offset + (central ? 46 : 30), name.Length).SequenceEqual(name)) continue;
            int field = offset + (central ? 24 : 22);
            int length = BitConverter.ToInt32(package, field);
            Assert.NotEqual(0, length);
            BitConverter.GetBytes(length + excess).CopyTo(package, field);
            changed++;
        }
        Assert.Equal(2, changed);
    }

    [Fact]
    public void XlsxNativePackage_RejectsUnknownWorkbookRelationshipTargetMode() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/_rels/workbook.xml.rels";
            XDocument relationships = PackageEntries.ReadXml(path, entryName);
            XNamespace packageRelationships = PackageRelationshipsNamespace;
            XElement worksheetRelationship = relationships.Root!
                .Elements(packageRelationships + "Relationship")
                .Single(element => ((string?)element.Attribute("Type"))?.EndsWith(
                    "/worksheet",
                    StringComparison.Ordinal) == true);
            worksheetRelationship.SetAttributeValue("TargetMode", "Bogus");
            ReplaceZipXml(path, entryName, relationships);

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);
            var xmlException = Assert.IsType<System.Xml.XmlException>(exception.InnerException);
            Assert.IsType<ArgumentException>(xmlException.InnerException);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(null)]
    [InlineData("application/xml")]
    [InlineData("application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml")]
    public void XlsxNativePackage_ValidatesChartSheetBeforeSkippingIt(string? contentType) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string relationshipId = "rIdChart";
            const string relationshipsEntry = "xl/_rels/workbook.xml.rels";
            XDocument relationships = PackageEntries.ReadXml(path, relationshipsEntry);
            XNamespace packageRelationships = PackageRelationshipsNamespace;
            relationships.Root!.Add(new XElement(
                packageRelationships + "Relationship",
                new XAttribute("Id", relationshipId),
                new XAttribute("Type", OfficeRelationshipsNamespace + "/chartsheet"),
                new XAttribute("Target", "chartsheets/chart.xml")));
            ReplaceZipXml(path, relationshipsEntry, relationships);

            const string workbookEntry = "xl/workbook.xml";
            XDocument workbook = PackageEntries.ReadXml(path, workbookEntry);
            XNamespace spreadsheet = workbook.Root!.Name.Namespace;
            XNamespace officeRelationships = OfficeRelationshipsNamespace;
            workbook.Root.Element(spreadsheet + "sheets")!.Add(new XElement(
                spreadsheet + "sheet",
                new XAttribute("name", "Chart"),
                new XAttribute("sheetId", "2"),
                new XAttribute(officeRelationships + "id", relationshipId)));
            ReplaceZipXml(path, workbookEntry, workbook);

            if (contentType != null) {
                const string typesEntry = "[Content_Types].xml";
                XDocument types = PackageEntries.ReadXml(path, typesEntry);
                types.Root!.Add(new XElement(types.Root.Name.Namespace + "Override",
                    new XAttribute("PartName", "/xl/chartsheets/chart.xml"), new XAttribute("ContentType", contentType)));
                ReplaceZipXml(path, typesEntry, types);
                using var archive = ZipFile.Open(path, ZipArchiveMode.Update);
                using var writer = new StreamWriter(archive.CreateEntry("xl/chartsheets/chart.xml").Open());
                writer.Write($"<chartsheet xmlns=\"{spreadsheet}\"/>");
            }

            if (contentType == null) {
                Assert.Throws<InvalidOperationException>(() => AssertCompactNumericRows(path));
            } else if (contentType == "application/xml") {
                var error = Assert.Throws<OfficeInvalidFileException>(() => AssertCompactNumericRows(path));
                Assert.Equal(OfficeLimitOwners.Excel, error.Owner);
                Assert.IsType<InvalidDataException>(error.InnerException);
            } else {
                AssertCompactNumericRows(path);
            }
        } finally {
            File.Delete(path);
        }
    }

#if !NETFRAMEWORK
    [Fact]
    public void XlsxNativePackage_IgnoresUnusedZipEntryUnsupportedByNativeIndex() {
        string path = CreateCompactFastPathWorkbook();
        try {
            using (ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Update)) {
                archive.CreateEntry(" ");
            }

            AssertCompactNumericRows(path);
        } finally {
            File.Delete(path);
        }
    }
#endif

    private static void RewriteCompactWorksheetPart(
        string path,
        string physicalEntryName,
        string relationshipTarget,
        string contentTypePartName) {
        const string originalEntryName = "xl/worksheets/sheet1.xml";
        byte[] worksheet = PackageEntries.ReadBytes(path, originalEntryName);
        using (ZipArchive archive = ZipFile.Open(path, ZipArchiveMode.Update)) {
            archive.GetEntry(originalEntryName)!.Delete();
            ZipArchiveEntry replacement = archive.CreateEntry(
                physicalEntryName,
                CompressionLevel.Optimal);
            using Stream output = replacement.Open();
            output.Write(worksheet, 0, worksheet.Length);
        }

        const string relationshipsEntry = "xl/_rels/workbook.xml.rels";
        XDocument relationships = PackageEntries.ReadXml(path, relationshipsEntry);
        XNamespace packageRelationships = PackageRelationshipsNamespace;
        XElement worksheetRelationship = relationships.Root!
            .Elements(packageRelationships + "Relationship")
            .Single(element => ((string?)element.Attribute("Type"))?.EndsWith(
                "/worksheet",
                StringComparison.Ordinal) == true);
        worksheetRelationship.SetAttributeValue("Target", relationshipTarget);
        ReplaceZipXml(path, relationshipsEntry, relationships);

        const string contentTypesEntry = "[Content_Types].xml";
        XDocument contentTypes = PackageEntries.ReadXml(path, contentTypesEntry);
        XNamespace contentTypeNamespace =
            "http://schemas.openxmlformats.org/package/2006/content-types";
        XElement worksheetOverride = contentTypes.Root!
            .Elements(contentTypeNamespace + "Override")
            .Single(element => string.Equals(
                (string?)element.Attribute("PartName"),
                "/" + originalEntryName,
                StringComparison.Ordinal));
        worksheetOverride.SetAttributeValue("PartName", contentTypePartName);
        ReplaceZipXml(path, contentTypesEntry, contentTypes);
    }

    private static void ReplaceZipXml(string path, string entryName, XDocument document) =>
        PackageEntries.Replace(path, entryName, document.ToString(SaveOptions.DisableFormatting));
}
