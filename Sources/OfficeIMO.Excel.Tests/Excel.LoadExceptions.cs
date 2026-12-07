using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_LoadMissingFile_ThrowsWithPath() {
            string filePath = Path.Combine(_directoryWithFiles, "missing.xlsx");
            var ex = Assert.Throws<FileNotFoundException>(() => ExcelDocument.Load(filePath));
            Assert.Equal($"File '{filePath}' doesn't exist.", ex.Message);
        }

        [Fact]
        public void Test_LoadNullPath_ThrowsArgumentNullException() {
            var ex = Assert.Throws<ArgumentNullException>(() => ExcelDocument.Load((string)null!));
            Assert.Equal("filePath", ex.ParamName);
        }

        [Fact]
        public async Task Test_LoadAsyncMissingFile_ThrowsWithPath() {
            string filePath = Path.Combine(_directoryWithFiles, "missingAsync.xlsx");
            var ex = await Assert.ThrowsAsync<FileNotFoundException>(() => ExcelDocument.LoadAsync(filePath));
            Assert.Equal($"File '{filePath}' doesn't exist.", ex.Message);
        }

        [Fact]
        public async Task Test_LoadAsyncNullPath_ThrowsArgumentNullException() {
            var ex = await Assert.ThrowsAsync<ArgumentNullException>(() => ExcelDocument.LoadAsync((string)null!));
            Assert.Equal("filePath", ex.ParamName);
        }

        [Fact]
        public void Test_LoadInvalidAppPropsContentType_ThrowsHelpfulIOException()
        {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fileStream, ZipArchiveMode.Update, leaveOpen: false))
            {
                Assert.NotNull(archive.GetEntry("docProps/app.xml"));
                var contentTypes = archive.GetEntry("[Content_Types].xml") ?? throw new InvalidOperationException("Missing content types.");
                contentTypes.Delete();
                var replacement = archive.CreateEntry("[Content_Types].xml", CompressionLevel.NoCompression);
                using var replacementStream = replacement.Open();
                using var writer = new StreamWriter(replacementStream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
                writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n");
                writer.Write("  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n");
                writer.Write("  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n");
                writer.Write("  <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n");
                writer.Write("  <Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>\n");
                writer.Write("  <Override PartName=\"/docProps/app.xml\" ContentType=\"application/xml\">");
                // Intentionally omit the closing tag to mimic a corrupted declaration that still references /docProps/app.xml
            }

            var exception = Assert.Throws<IOException>(() => ExcelDocument.Load(filePath));
            Assert.Contains("invalid content type for '/docProps/app.xml'", exception.Message);
            Assert.IsType<XmlException>(exception.InnerException);
        }

        [Fact]
        public void Test_ReaderOpenInvalidAppPropsContentType_ThrowsHelpfulIOException()
        {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fileStream, ZipArchiveMode.Update, leaveOpen: false))
            {
                Assert.NotNull(archive.GetEntry("docProps/app.xml"));
                var contentTypes = archive.GetEntry("[Content_Types].xml") ?? throw new InvalidOperationException("Missing content types.");
                contentTypes.Delete();
                var replacement = archive.CreateEntry("[Content_Types].xml", CompressionLevel.NoCompression);
                using var replacementStream = replacement.Open();
                using var writer = new StreamWriter(replacementStream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
                writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n");
                writer.Write("  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n");
                writer.Write("  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n");
                writer.Write("  <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n");
                writer.Write("  <Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>\n");
                writer.Write("  <Override PartName=\"/docProps/app.xml\" ContentType=\"application/xml\">");
            }

            var exception = Assert.Throws<IOException>(() => ExcelDocumentReader.Open(filePath));
            Assert.Contains("invalid content type for '/docProps/app.xml'", exception.Message);
            Assert.IsType<XmlException>(exception.InnerException);
        }

        [Fact]
        public void Test_ReaderOpenInvalidAppPropsContentTypeStream_ThrowsHelpfulIOException()
        {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            using (var fileStream = new FileStream(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            using (var archive = new ZipArchive(fileStream, ZipArchiveMode.Update, leaveOpen: false))
            {
                Assert.NotNull(archive.GetEntry("docProps/app.xml"));
                var contentTypes = archive.GetEntry("[Content_Types].xml") ?? throw new InvalidOperationException("Missing content types.");
                contentTypes.Delete();
                var replacement = archive.CreateEntry("[Content_Types].xml", CompressionLevel.NoCompression);
                using var replacementStream = replacement.Open();
                using var writer = new StreamWriter(replacementStream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n");
                writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n");
                writer.Write("  <Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n");
                writer.Write("  <Default Extension=\"xml\" ContentType=\"application/xml\"/>\n");
                writer.Write("  <Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>\n");
                writer.Write("  <Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>\n");
                writer.Write("  <Override PartName=\"/docProps/app.xml\" ContentType=\"application/xml\">");
            }

            using var stream = new MemoryStream(File.ReadAllBytes(filePath));
            var exception = Assert.Throws<IOException>(() => ExcelDocumentReader.Open(stream));
            Assert.Contains("invalid content type for '/docProps/app.xml'", exception.Message);
            Assert.IsType<XmlException>(exception.InnerException);
        }

        [Fact]
        public void Test_LoadNormalizedPathWithAutoSave_PersistsChangesOnDispose() {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(_directoryWithFiles, "LoadNormalizedAutoSave.xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            PackageEntries.RewriteXml(filePath, "[Content_Types].xml", root => {
                var appOverride = GetOrAddAppPropertiesOverride(root);
                appOverride.SetAttributeValue("ContentType", "application/xml");
            }, LoadOptions.PreserveWhitespace);

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { PersistenceMode = OfficeIMO.DocumentPersistenceMode.SaveOnDispose })) {
                document.Sheets[0].Cell(1, 1).Value("Normalized");
            }

            byte[] savedBytes = File.ReadAllBytes(filePath);
            using var memory = new MemoryStream(savedBytes);
            using (var reloaded = ExcelDocument.Load(memory)) {
                Assert.True(reloaded.Sheets[0].TryGetCellText(1, 1, out var value));
                Assert.Equal("Normalized", value);
            }
        }

        [Fact]
        public void Test_LoadWithAutoSave_PersistsSharedStringTableChangesOnDispose() {
            string filePath = Path.Combine(_directoryWithFiles, "LoadAutoSaveSharedStrings.xlsx");

            try {
                using (var document = ExcelDocument.Create(filePath)) {
                    var sheet = document.AddSheet("Data");
                    sheet.Cell(1, 1).Value("Initial");
                    document.Save();
                }

                using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { PersistenceMode = OfficeIMO.DocumentPersistenceMode.SaveOnDispose })) {
                    document.Sheets[0].Cell(1, 1).Value("Updated");
                }

                using var reader = ExcelDocumentReader.Open(filePath);
                object?[,] values = reader.GetSheet("Data").ReadRange("A1:A1");

                Assert.Equal("Updated", values[0, 0]);
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void Test_ReaderOpenNormalizedPath_CanReadWorkbook() {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(_directoryWithFiles, "ReaderOpenNormalized.xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            PackageEntries.RewriteXml(filePath, "[Content_Types].xml", root => {
                var appOverride = GetOrAddAppPropertiesOverride(root);
                appOverride.SetAttributeValue("ContentType", "application/xml");
            }, LoadOptions.PreserveWhitespace);

            using var reader = ExcelDocumentReader.Open(filePath);
            var sheetNames = reader.GetSheetNames();
            Assert.NotEmpty(sheetNames);
        }

        [Fact]
        public void Test_ReaderOpenNormalizedStream_CanReadWorkbook() {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(_directoryWithFiles, "ReaderOpenNormalizedStream.xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            PackageEntries.RewriteXml(filePath, "[Content_Types].xml", root => {
                var appOverride = GetOrAddAppPropertiesOverride(root);
                appOverride.SetAttributeValue("ContentType", "application/xml");
            }, LoadOptions.PreserveWhitespace);

            using var stream = new MemoryStream(File.ReadAllBytes(filePath));
            using var reader = ExcelDocumentReader.Open(stream);
            var sheetNames = reader.GetSheetNames();
            Assert.NotEmpty(sheetNames);
        }

        [Fact]
        public void Test_LoadWithSaveOnDispose_AtomicallyReplacesSourceWhileReadHandleIsOpen() {
            string sourcePath = Path.Combine(_directoryDocuments, "BasicExcel.xlsx");
            string filePath = Path.Combine(_directoryWithFiles, "LoadAutoSaveCopyBackFailure.xlsx");
            File.Copy(sourcePath, filePath, overwrite: true);

            using var fileLock = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions {
                PersistenceMode = OfficeIMO.DocumentPersistenceMode.SaveOnDispose
            })) {
                document.Sheets[0].Cell(1, 1).Value("Updated");
            }

            using var reloaded = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions {
                AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly
            });
            Assert.True(reloaded.Sheets[0].TryGetCellText(1, 1, out string? value));
            Assert.Equal("Updated", value);
        }

        private static XElement GetOrAddAppPropertiesOverride(XElement root) {
            XNamespace ns = root.Name.Namespace;
            var appOverride = root.Elements(ns + "Override")
                .FirstOrDefault(e => string.Equals((string?)e.Attribute("PartName"), "/docProps/app.xml", StringComparison.OrdinalIgnoreCase));
            if (appOverride != null) {
                return appOverride;
            }

            appOverride = new XElement(ns + "Override",
                new XAttribute("PartName", "/docProps/app.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.extended-properties+xml"));
            root.Add(appOverride);
            return appOverride;
        }

        [Fact]
        public void Test_LoadSheetWhoseRelationshipResolvesToNoPart_RejectsAsInvalidData() {
            byte[] package = EditBasicExcelEntry("xl/workbook.xml", xml => xml.Replace("sheetId=\"2\" r:id=\"rId2\"", "sheetId=\"2\" r:id=\"rId99\""));

            Exception? exception = Record.Exception(() => {
                using ExcelDocument document = ExcelDocument.Load(new MemoryStream(package));
                _ = document.Sheets;
            });

            Assert.True(exception is InvalidDataException or IOException { InnerException: InvalidDataException },
                $"Expected a malformed-package rejection, got {exception?.GetType().Name}: {exception?.Message}");
        }

        [Fact]
        public void Test_LoadPackageWithoutWorkbookPart_RejectsAsInvalidData() {
            // Without the workbook part and the package relationships, nothing names the workbook.
            byte[] package = EditBasicExcelPackage(archive => {
                archive.GetEntry("xl/workbook.xml")!.Delete();
                archive.GetEntry("_rels/.rels")!.Delete();
            });

            var exception = Assert.Throws<IOException>(() => ExcelDocument.Load(new MemoryStream(package)));
            Assert.IsType<InvalidDataException>(exception.InnerException);
        }

        public static IEnumerable<object[]> MalformedButReadablePackages() {
            // A sheetId that is not a number reads as absent.
            yield return new object[] { "non-numeric sheetId", (Action<ZipArchive>)(archive =>
                ReplaceEntryText(archive, "xl/workbook.xml", xml => xml.Replace("sheetId=\"1\"", "sheetId=\"one\""))) };
        }

        [Theory]
        [MemberData(nameof(MalformedButReadablePackages))]
        public void Test_LoadMalformedPackageMetadata_KeepsReadableSheets(string description, Action<ZipArchive> damage) {
            byte[] package = EditBasicExcelPackage(damage);

            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(package));

            Assert.True(document.Sheets.Count > 0, description);
            Assert.Contains(document.Sheets, sheet => sheet.Name == "Sheet1");
        }

        [Fact]
        public void Test_LoadPackageWithNulCharacterInEntryName_KeepsReadableSheets() {
            // With an inherited XML content type, an entry name XML cannot carry is not declared as a part.
            // ZipArchive on .NET Framework refuses such a name, so the entry is written under a placeholder of the same
            // length and renamed in the local header and the central directory.
            byte[] package = EditBasicExcelPackage(archive => {
                ReplaceEntryText(archive, "[Content_Types].xml", xml => xml.Replace("Extension=\"xml\" ContentType=\"application/xml\"",
                    "Extension=\"xml\" ContentType=\"application/vnd.ms-excel.custom+xml\""));
                WriteEntryText(archive, "custom/a~b.xml", "<a/>");
            });
            byte[] placeholder = Encoding.ASCII.GetBytes("custom/a~b.xml");
            int renamed = 0;
            for (int index = 0; index <= package.Length - placeholder.Length; index++) {
                int matched = 0;
                while (matched < placeholder.Length && package[index + matched] == placeholder[matched]) matched++;
                if (matched < placeholder.Length) continue;
                package[index + 8] = 0;
                renamed++;
            }
            Assert.Equal(2, renamed);

            // ZipArchive on .NET Framework cannot open the package at all, so there it is rejected as malformed.
            if (System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription.StartsWith(".NET Framework", StringComparison.Ordinal)) {
                var exception = Assert.Throws<OfficePackageSecurityException>(() => ExcelDocument.Load(new MemoryStream(package)));
                Assert.Equal(OfficePackageSecurityRule.MalformedPackage, exception.Rule);
                return;
            }
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(package));

            Assert.Contains(document.Sheets, sheet => sheet.Name == "Sheet1");
        }

        [Fact]
        public void Test_LoadPackageWithMalformedRelationshipPartNames_KeepsReadableSheets() {
            // A package with damaged entry names in its _rels folders.
            using var buffer = new MemoryStream();
            using (FileStream file = File.OpenRead(Path.Combine(_directoryDocuments, "Fuzzing", "xlsx-relationship-part-name.xlsx.gz")))
            using (var gzip = new System.IO.Compression.GZipStream(file, System.IO.Compression.CompressionMode.Decompress)) gzip.CopyTo(buffer);
            buffer.Position = 0;

            using ExcelDocument document = ExcelDocument.Load(buffer);

            Assert.NotEmpty(document.Sheets);
        }

        private byte[] EditBasicExcelEntry(string entryName, Func<string, string> edit) =>
            EditBasicExcelPackage(archive => ReplaceEntryText(archive, entryName, edit));

        private byte[] EditBasicExcelPackage(Action<ZipArchive> edit) {
            using var buffer = new MemoryStream();
            using (FileStream source = File.OpenRead(Path.Combine(_directoryDocuments, "BasicExcel.xlsx"))) source.CopyTo(buffer);
            using (var archive = new ZipArchive(buffer, ZipArchiveMode.Update, leaveOpen: true)) edit(archive);
            return buffer.ToArray();
        }

        private static void ReplaceEntryText(ZipArchive archive, string entryName, Func<string, string> edit) {
            ZipArchiveEntry entry = archive.GetEntry(entryName) ?? throw new InvalidOperationException("Missing " + entryName);
            string text;
            using (var reader = new StreamReader(entry.Open(), Encoding.UTF8)) text = reader.ReadToEnd();
            string edited = edit(text);
            Assert.NotEqual(text, edited);
            entry.Delete();
            WriteEntryText(archive, entryName, edited);
        }

        private static void WriteEntryText(ZipArchive archive, string entryName, string text) {
            using var writer = new StreamWriter(archive.CreateEntry(entryName).Open(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            writer.Write(text);
        }
    }
}
