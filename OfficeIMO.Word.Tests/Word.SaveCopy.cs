using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void SaveCopy_DoesNotChangeAssociatedPath() {
            var originalPath = Path.Combine(_directoryWithFiles, "SaveCopyOriginal.docx");
            var copyPath = Path.Combine(_directoryWithFiles, "SaveCopy.docx");

            File.Delete(originalPath);
            File.Delete(copyPath);

            using (var document = WordDocument.Create(originalPath)) {
                document.AddParagraph("Test");
                document.Save();

                Assert.Equal(originalPath, document.FilePath);

                document.SaveCopy(copyPath);
                Assert.Empty(document.OpenXmlSdkFallbacks);
                Assert.Equal(originalPath, document.FilePath);
                Assert.True(File.Exists(copyPath));
                using var newDoc = WordDocument.Load(copyPath);
                Assert.Equal(copyPath, newDoc.FilePath);
                Assert.Single(newDoc.Paragraphs);
            }

            using var loaded = WordDocument.Load(copyPath);
            Assert.Single(loaded.Paragraphs);
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public async Task SaveCopyRemovesVbaFromDocxEvenWhenMainContentTypeIsDocx(bool asynchronous) {
            string macroDocument = Path.Combine(_directoryWithFiles, "Source.docm");
            using (WordDocument source = WordDocument.Create(macroDocument)) {
                source.AddMacro(Path.Combine(_directoryDocuments, "vbaProject.bin"));
                source.Save();
            }
            using var content = new MemoryStream();
            byte[] macroBytes = File.ReadAllBytes(macroDocument);
            content.Write(macroBytes, 0, macroBytes.Length);
            using (var archive = new ZipArchive(content, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry catalog = archive.GetEntry("[Content_Types].xml")!;
                XElement root;
                using (Stream input = catalog.Open()) root = XElement.Load(input);
                XElement mainType = root.Elements().FirstOrDefault(part => (string?)part.Attribute("PartName") == "/word/document.xml")
                    ?? root.Elements().Single(part => (string?)part.Attribute("Extension") == "xml");
                mainType.SetAttributeValue("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
                catalog.Delete();
                using Stream output = archive.CreateEntry("[Content_Types].xml").Open();
                root.Save(output);
            }

            content.Position = 0;
            using WordDocument document = WordDocument.Load(content);
#if NET
            Assert.True(document.IsSdkDeferred);
#endif
            string copy = Path.Combine(_directoryWithFiles, "MacroFree.docx");
            if (asynchronous) await document.SaveCopyAsync(copy);
            else document.SaveCopy(copy);

            using var reopened = WordprocessingDocument.Open(copy, false);
            Assert.Null(reopened.MainDocumentPart!.VbaProjectPart);
            Assert.True(document.HasMacros);
        }

        [Fact]
        public async Task SaveCopyAsync_DoesNotChangeAssociatedPath() {
            string originalPath = Path.Combine(_directoryWithFiles, "SaveCopyAsyncOriginal.docx");
            string copyPath = Path.Combine(_directoryWithFiles, "SaveCopyAsyncCopy.docx");
            File.Delete(originalPath);
            File.Delete(copyPath);

            await using WordDocument document = WordDocument.Create(originalPath);
            document.AddParagraph("Async copy");
            document.Save();
            await document.SaveCopyAsync(copyPath);

            Assert.Empty(document.OpenXmlSdkFallbacks);
            Assert.Equal(originalPath, document.FilePath);
            using WordDocument copy = WordDocument.Load(copyPath);
            Assert.Equal("Async copy", Assert.Single(copy.Paragraphs).Text);
        }
    }
}
