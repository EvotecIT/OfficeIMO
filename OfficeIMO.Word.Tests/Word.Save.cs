using System.IO.Packaging;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;
using System.Xml.Linq;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains tests for saving Word documents.
    /// </summary>
    public partial class Word {

        [Fact]
        public void Test_Save() {
            var filePath1 = Path.Combine(_directoryWithFiles, "FirstDocument11.docx");
            var filePath2 = Path.Combine(_directoryWithFiles, "FirstDocument12.docx");
            var filePath3 = Path.Combine(_directoryWithFiles, "FirstDocument13.docx");
            var filePath4 = Path.Combine(_directoryWithFiles, "FirstDocument14.docx");

            File.Delete(filePath1);
            File.Delete(filePath2);
            File.Delete(filePath3);
            File.Delete(filePath4);

            using (var document = WordDocument.Create()) {
                document.Properties.Title = "This is my title";
                document.Properties.Creator = "Przemysław Kłys";
                document.Properties.Keywords = "word, docx, test";

                Assert.Empty(document.Paragraphs);

                document.AddParagraph("This is my test in document 1");

                Assert.False(File.Exists(filePath1));

                document.Save(filePath1);

                Assert.True(File.Exists(filePath1));
                Assert.False(filePath1.IsFileLocked());

                Assert.Single(document.Paragraphs);

                document.AddParagraph("This is my test in document 2");

                document.Save(filePath2);

                Assert.Equal(2, document.Paragraphs.Count);

                Assert.True(File.Exists(filePath2));
                Assert.False(filePath2.IsFileLocked());

                document.AddParagraph("This is my test in document 3");

                Assert.Equal(3, document.Paragraphs.Count);

                document.Save(filePath3);

                Assert.True(File.Exists(filePath3));
                Assert.False(filePath3.IsFileLocked());

                Assert.True(HasUnexpectedElements(document) == false, "Document has unexpected elements. Order of elements matters!");
            }

            Assert.False(filePath1.IsFileLocked());
            Assert.False(filePath2.IsFileLocked());
            Assert.False(filePath3.IsFileLocked());

            using (var document = WordDocument.Load(filePath1)) {
                Assert.Single(document.Paragraphs);
                Assert.False(filePath1.IsFileLocked());
            }
            using (var document = WordDocument.Load(filePath2)) {
                Assert.Equal(2, document.Paragraphs.Count);
                Assert.False(filePath2.IsFileLocked());
            }
            using (var document = WordDocument.Load(filePath3)) {
                Assert.False(filePath3.IsFileLocked());

                Assert.Equal(3, document.Paragraphs.Count);
                document.AddParagraph("More paragraphs!");
                Assert.Equal(4, document.Paragraphs.Count);
                document.Save(filePath4);
            }

            Assert.False(filePath1.IsFileLocked());
            Assert.False(filePath2.IsFileLocked());
            Assert.False(filePath3.IsFileLocked());
            Assert.False(filePath4.IsFileLocked());

            using (var document = WordDocument.Load(filePath3)) {
                Assert.Equal(3, document.Paragraphs.Count);
                Assert.False(filePath3.IsFileLocked());
            }
            using (var document = WordDocument.Load(filePath4)) {
                Assert.Equal(4, document.Paragraphs.Count);
                Assert.False(filePath4.IsFileLocked());
            }

            Assert.False(filePath1.IsFileLocked());
            Assert.False(filePath2.IsFileLocked());
            Assert.False(filePath3.IsFileLocked());
            Assert.False(filePath4.IsFileLocked());
        }

        [Fact]
        public void Test_Dispose() {
            var filePath1 = Path.Combine(_directoryWithFiles, "DisposeTesting.docx");
            File.Delete(filePath1);

            Assert.False(File.Exists(filePath1));

            using var document = WordDocument.Create(filePath1);
            document.Properties.Title = "This is my title";
            document.Properties.Creator = "Przemysław Kłys";
            document.Properties.Keywords = "word, docx, test";

            document.AddParagraph("This is my test");

            Assert.False(filePath1.IsFileLocked());

            document.Save();

            Assert.False(filePath1.IsFileLocked());
            Assert.True(File.Exists(filePath1));
        }

        [Fact]
        public void Test_SaveToStream() {
            using var document = WordDocument.Create();
            document.Properties.Title = "This is my title";
            document.Properties.Creator = "Przemysław Kłys";
            document.Properties.Keywords = "word, docx, test";
            document.AddParagraph("Hello world!");

            using var outputStream = new MemoryStream();
            document.Save(outputStream);

            using (var openXmlDoc = WordprocessingDocument.Open(outputStream, false)) {
                Assert.NotNull(openXmlDoc.MainDocumentPart);
            }
            outputStream.Seek(0, SeekOrigin.Begin);

            using var resultDoc = WordDocument.Load(outputStream);

            Assert.True(resultDoc.Properties.Title == "This is my title");
            Assert.True(resultDoc.Properties.Creator == "Przemysław Kłys");
            Assert.True(resultDoc.Properties.Keywords == "word, docx, test");

            var paragraph = Assert.Single(resultDoc.Paragraphs);
            Assert.Equal("Hello world!", paragraph.Text);
        }


        [Fact]
        public void Test_SaveToStreamAndFile() {
            var filePath = Path.Combine(_directoryWithFiles, "DisposeTesting1.docx");
            File.Delete(filePath);

            Assert.False(File.Exists(filePath));

            using var document = WordDocument.Create();
            document.Properties.Title = "This is my title";
            document.Properties.Creator = "Przemysław Kłys";
            document.Properties.Keywords = "word, docx, test";
            document.AddParagraph("Hello world!");

            using var outputStream = new MemoryStream();
            document.Save(outputStream);

            using (var openXmlDoc = WordprocessingDocument.Open(outputStream, false)) {
                Assert.NotNull(openXmlDoc.MainDocumentPart);
            }
            outputStream.Seek(0, SeekOrigin.Begin);

            using (var fileStream = new FileStream(filePath, FileMode.Create, FileAccess.Write)) {
                outputStream.CopyTo(fileStream);
            }

            using (var resultDoc = WordDocument.Load(filePath)) {
                Assert.True(resultDoc.Properties.Title == "This is my title");
                Assert.True(resultDoc.Properties.Creator == "Przemysław Kłys");
                Assert.True(resultDoc.Properties.Keywords == "word, docx, test");

                var paragraph = Assert.Single(resultDoc.Paragraphs);
                Assert.Equal("Hello world!", paragraph.Text);

                resultDoc.Save();
            }

            using (var resultDoc = WordDocument.Load(filePath)) {
                Assert.True(resultDoc.Properties.Title == "This is my title");
                Assert.True(resultDoc.Properties.Creator == "Przemysław Kłys");
                Assert.True(resultDoc.Properties.Keywords == "word, docx, test");
            }
        }

        [Fact]
        public void Test_SaveToStreamValidity() {
            using var document = WordDocument.Create();
            document.AddParagraph("Test");

            using var outputStream = new MemoryStream();
            document.Save(outputStream);

            Assert.Equal(0, outputStream.Position);

            using var openXmlDoc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(outputStream, false);
            Assert.NotNull(openXmlDoc.MainDocumentPart);
        }

        [Fact]
        public void Test_SaveToStream_RunsCompatibilityFixerAndLeavesStreamOpen() {
            using var document = WordDocument.Create();
            document.AddParagraph("Stream compatibility");

            using var outputStream = new MemoryStream();
            document.Save(outputStream);

            Assert.True(outputStream.CanRead);
            Assert.Equal(0, outputStream.Position);
            AssertAllRelationshipTargetsNormalized(outputStream);

            outputStream.Position = 0;
            using var reloaded = WordDocument.Load(outputStream);
            var paragraph = Assert.Single(reloaded.Paragraphs);
            Assert.Equal("Stream compatibility", paragraph.Text);
        }

        [Fact]
        public void Test_CreateDocumentInStream() {
            using var stream = new MemoryStream();
            using var document = WordDocument.Create(stream);
            document.AddParagraph("Stream paragraph");

            document.Save(stream);

            using (var openXmlDoc = WordprocessingDocument.Open(stream, false)) {
                Assert.NotNull(openXmlDoc.MainDocumentPart);
            }
            stream.Seek(0, SeekOrigin.Begin);

            using var loadedDoc = WordDocument.Load(stream);
            var paragraph = Assert.Single(loadedDoc.Paragraphs);
            Assert.Equal("Stream paragraph", paragraph.Text);
        }

        [Fact]
        public void Test_SaveWithoutFilePath_UsesOriginalStream() {
            using var stream = new MemoryStream();
            using (var document = WordDocument.Create(stream)) {
                document.AddParagraph("Hello original stream");
                document.Save();
            }

            var bytes = stream.ToArray();
            using (var openXmlDoc = WordprocessingDocument.Open(new MemoryStream(bytes), false)) {
                Assert.NotNull(openXmlDoc.MainDocumentPart);
            }

            using var loadedDoc = WordDocument.Load(new MemoryStream(bytes));
            var paragraph = Assert.Single(loadedDoc.Paragraphs);
            Assert.Equal("Hello original stream", paragraph.Text);
        }
       
        [Fact]
        public void Test_SaveReadOnlyDocument_ThrowsInvalidOperationException() {
            var filePath = Path.Combine(_directoryWithFiles, "ReadOnlyDocument.docx");
            using (var document = WordDocument.Create(filePath)) {
                document.AddParagraph("Test");
                document.Save();
            }

            using var readOnlyDocument = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly });
            Assert.Throws<InvalidOperationException>(() => readOnlyDocument.Save());
            using var outputStream = new MemoryStream();
            Assert.Throws<InvalidOperationException>(() => readOnlyDocument.Save(outputStream));
        }

        [Fact]
        public async Task Test_SaveAsync_PreservesReadOnlyDestination() {
            string destinationPath = Path.Combine(_directoryWithFiles, $"ReadOnlyAsync_{Guid.NewGuid():N}.docx");
            byte[] originalBytes = { 1, 2, 3, 4 };
            File.WriteAllBytes(destinationPath, originalBytes);
            var destination = new FileInfo(destinationPath) { IsReadOnly = true };

            try {
                using WordDocument document = WordDocument.Create();
                document.AddParagraph("Must not replace the read-only target");

                await Assert.ThrowsAsync<IOException>(() => document.SaveAsync(destinationPath));

                Assert.Equal(originalBytes, File.ReadAllBytes(destinationPath));
            } finally {
                destination.IsReadOnly = false;
                File.Delete(destinationPath);
            }
        }

        [Fact]
        public async Task Test_SaveAsync_DocStreamDoesNotBecomeDefaultDocxSaveTarget() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph("Legacy stream target");
            using var legacyStream = new MemoryStream();

            await document.SaveAsync(legacyStream, WordFileFormat.Doc);
            byte[] legacyBytes = legacyStream.ToArray();

            document.AddParagraph("Must not overwrite the DOC stream as DOCX");
            Assert.Throws<InvalidOperationException>(() => document.Save());
            Assert.Equal(legacyBytes, legacyStream.ToArray());
            Assert.Equal(new byte[] { 0xd0, 0xcf, 0x11, 0xe0 }, legacyBytes.Take(4));
        }

        [Fact]
        public void Test_Save_RunsCompatibilityFixerAndReloads() {
            var filePath = Path.Combine(_directoryWithFiles, "CompatibilityFixerFile.docx");
            File.Delete(filePath);

            using (var document = WordDocument.Create()) {
                document.AddParagraph("Compatibility");
                document.Save(filePath);
            }

            Assert.True(File.Exists(filePath));

            using (var package = Package.Open(filePath, FileMode.Open, FileAccess.Read)) {
                var relsUri = new Uri("/word/_rels/document.xml.rels", UriKind.Relative);
                Assert.True(package.PartExists(relsUri));
                var part = package.GetPart(relsUri);
                using var relStream = part.GetStream(FileMode.Open, FileAccess.Read);
                var rels = XDocument.Load(relStream);
                var targets = rels.Root?.Elements().Select(e => e.Attribute("Target")?.Value).Where(v => !string.IsNullOrEmpty(v)) ?? Enumerable.Empty<string>();
                Assert.All(targets, target => Assert.False(target!.StartsWith("/word/", StringComparison.Ordinal), $"Relationship target '{target}' should not start with '/word/'."));
            }

            using var reloaded = WordDocument.Load(filePath);
            var paragraph = Assert.Single(reloaded.Paragraphs);
            Assert.Equal("Compatibility", paragraph.Text);
        }

        [Fact]
        public void Test_ToDocx_RunsCompatibilityFixerAndStreamReadable() {
            using var document = WordDocument.Create();
            document.AddParagraph("Byte array compatibility");

            byte[] data = document.ToBytes();

            using var inspectionStream = new MemoryStream(data);
            using (var package = Package.Open(inspectionStream, FileMode.Open, FileAccess.Read)) {
                var relsUri = new Uri("/word/_rels/document.xml.rels", UriKind.Relative);
                Assert.True(package.PartExists(relsUri));
                var part = package.GetPart(relsUri);
                using var relStream = part.GetStream(FileMode.Open, FileAccess.Read);
                var rels = XDocument.Load(relStream);
                var targets = rels.Root?.Elements().Select(e => e.Attribute("Target")?.Value).Where(v => !string.IsNullOrEmpty(v)) ?? Enumerable.Empty<string>();
                Assert.All(targets, target => Assert.False(target!.StartsWith("/word/", StringComparison.Ordinal), $"Relationship target '{target}' should not start with '/word/'."));
            }

            inspectionStream.Position = 0;
            using var openXml = WordprocessingDocument.Open(inspectionStream, false);
            Assert.NotNull(openXml.MainDocumentPart);

            inspectionStream.Position = 0;
            using var reloaded = WordDocument.Load(inspectionStream);
            var paragraph = Assert.Single(reloaded.Paragraphs);
            Assert.Equal("Byte array compatibility", paragraph.Text);
        }

        [Fact]
        public void Test_SaveKeepsStoredBytesOfUntouchedPartsAcrossRepeatedSaves() {
            byte[] source = File.ReadAllBytes(Path.Combine(_directoryDocuments, "DocumentWithImages.docx"));
            Dictionary<string, byte[]> sourceEntries = ReadStoredZipEntries(source);
            string[] media = sourceEntries.Keys.Where(name => name.StartsWith("word/media/", StringComparison.Ordinal)).ToArray();
            Assert.NotEmpty(media);

            using var input = new MemoryStream(source, writable: false);
            using var document = WordDocument.Load(input);
            int images = document.Images.Count;
            document.AddParagraph("First save");
            byte[] first = document.ToBytes();
            document.AddParagraph("Second save");
            byte[] second = document.ToBytes();

            foreach (byte[] saved in new[] { first, second }) {
                Dictionary<string, byte[]> savedEntries = ReadStoredZipEntries(saved);
                foreach (string name in media) {
                    Assert.Equal(sourceEntries[name], savedEntries[name]);
                }
            }
            using var reloaded = WordDocument.Load(new MemoryStream(second, writable: false));
            Assert.Equal(new[] { "First save", "Second save" }, reloaded.Paragraphs.Skip(reloaded.Paragraphs.Count - 2).Select(paragraph => paragraph.Text));
            Assert.Equal(images, reloaded.Images.Count);
        }

        [Fact]
        public void Test_RepeatedSavesOfLargeBodyKeepOnlyCurrentContent() {
            // Several hundred kilobytes of body XML, so the main part spans more than one buffer block.
            const int count = 3000;
            using var document = WordDocument.Create();
            for (int index = 0; index < count; index++) {
                document.AddParagraph("Paragraph " + index + " carries enough text to make the body part large.");
            }
            byte[] large = document.ToBytes();
            foreach (WordParagraph paragraph in document.Paragraphs.Skip(2).ToList()) paragraph.Remove();
            document.ToBytes();
            document.AddParagraph("After shrinking");
            byte[] shrunk = document.ToBytes();

            using (var reloaded = WordDocument.Load(new MemoryStream(shrunk, writable: false))) {
                Assert.Equal(
                    new[] { "Paragraph 0 carries enough text to make the body part large.", "Paragraph 1 carries enough text to make the body part large.", "After shrinking" },
                    reloaded.Paragraphs.Select(paragraph => paragraph.Text));
            }

            byte[] edited;
            using (var loaded = WordDocument.Load(new MemoryStream(large, writable: false))) {
                Assert.Equal(count, loaded.Paragraphs.Count);
                loaded.AddParagraph("Added after loading");
                edited = loaded.ToBytes();
            }
            using var reloadedEdit = WordDocument.Load(new MemoryStream(edited, writable: false));
            List<WordParagraph> paragraphs = reloadedEdit.Paragraphs;
            Assert.Equal(count + 1, paragraphs.Count);
            Assert.Equal("Paragraph 2999 carries enough text to make the body part large.", paragraphs[count - 1].Text);
            Assert.Equal("Added after loading", paragraphs[count].Text);
        }

        [Fact]
        public void Test_AddParagraphAfterReplacingBodyThroughOpenXml_AppendsToCurrentBody() {
            using var document = WordDocument.Create();
            document.AddParagraph("Before replacement");
            MainDocumentPart main = document._wordprocessingDocument.MainDocumentPart!;

            main.Document!.Body = new DocumentFormat.OpenXml.Wordprocessing.Body();
            document.AddParagraph("After body replacement");
            Assert.Equal(new[] { "After body replacement" },
                main.Document.Body!.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().Select(paragraph => paragraph.InnerText));

            main.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(new DocumentFormat.OpenXml.Wordprocessing.Body());
            document.AddParagraph("After document replacement");

            using var reloaded = WordDocument.Load(new MemoryStream(document.ToBytes(), writable: false));
            Assert.Equal(new[] { "After document replacement" }, reloaded.Paragraphs.Select(paragraph => paragraph.Text));
        }

        /// <summary>Reads each ZIP entry's stored (compressed) bytes through the central directory.</summary>
        private static Dictionary<string, byte[]> ReadStoredZipEntries(byte[] package) {
            int end = package.Length - 22;
            while (BitConverter.ToUInt32(package, end) != 0x06054b50) end--;
            int count = BitConverter.ToUInt16(package, end + 10);
            int cursor = BitConverter.ToInt32(package, end + 16);
            var entries = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            for (int index = 0; index < count; index++) {
                int compressedSize = BitConverter.ToInt32(package, cursor + 20);
                int nameLength = BitConverter.ToUInt16(package, cursor + 28);
                int headerLength = 46 + nameLength + BitConverter.ToUInt16(package, cursor + 30) + BitConverter.ToUInt16(package, cursor + 32);
                int local = BitConverter.ToInt32(package, cursor + 42);
                string name = Encoding.UTF8.GetString(package, cursor + 46, nameLength);
                int payload = local + 30 + BitConverter.ToUInt16(package, local + 26) + BitConverter.ToUInt16(package, local + 28);
                entries.Add(name, package.Skip(payload).Take(compressedSize).ToArray());
                cursor += headerLength;
            }
            return entries;
        }

        private static void AssertAllRelationshipTargetsNormalized(Stream packageStream) {
            if (packageStream.CanSeek) {
                packageStream.Seek(0, SeekOrigin.Begin);
            }

            using (var package = Package.Open(packageStream, FileMode.Open, FileAccess.Read)) {
                var relsUri = new Uri("/word/_rels/document.xml.rels", UriKind.Relative);
                Assert.True(package.PartExists(relsUri));
                var part = package.GetPart(relsUri);
                using var relStream = part.GetStream(FileMode.Open, FileAccess.Read);
                var rels = XDocument.Load(relStream);
                var targets = rels.Root?.Elements().Select(e => e.Attribute("Target")?.Value).Where(v => !string.IsNullOrEmpty(v)) ?? Enumerable.Empty<string>();
                Assert.All(targets, target => Assert.False(target!.StartsWith("/word/", StringComparison.Ordinal), $"Relationship target '{target}' should not start with '/word/'."));
            }

            if (packageStream.CanSeek) {
                packageStream.Seek(0, SeekOrigin.Begin);
            }
        }

    }

}
