using System.IO.Packaging;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Word;

namespace OfficeIMO.Security.Tests {
    public sealed class OfficeVbaCarrierRecoveryTests {
        // Engine VBA edits stay in memory; storage is written only on save. A save that fails while
        // writing the project member must leave the carrier intact so a retry writes the same project.
        [Theory]
        [InlineData("excel")]
        [InlineData("word")]
        [InlineData("powerpoint")]
        public void FailedSaveWhileWritingTheProjectKeepsItForRetry(string host) {
            OfficeVbaProject project = OfficeVbaProject.Create();
            project.AddModule("Helpers", "'kept after a failed save");
            using IDisposable document = CreateWithProject(host, project, out Func<byte[]> extract, out Action<Stream> save);
            byte[] original = extract();

            using (var failing = new FailOnMemberStream("vbaProject.bin")) {
                Assert.Throws<IOException>(() => save(failing));
                Assert.True(failing.Failed);
            }

            Assert.Equal(original, extract());
            using var output = new MemoryStream();
            save(output);
            output.Position = 0;
            Assert.Equal(original, ReadSavedProject(host, output));
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void WordRejectsProjectWithMediaRelationshipBeforeChangingIt(bool nested) {
            OfficeVbaProject project = OfficeVbaProject.Create(); project.AddModule("Helpers", "'original");
            byte[] original = project.Write().ToBytes();
            using MemoryStream storage = new MemoryStream();
            Uri sourceUri;
            using (WordprocessingDocument document = WordprocessingDocument.Create(storage, WordprocessingDocumentType.MacroEnabledDocument)) {
                MainDocumentPart main = document.AddMainDocumentPart();
                main.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(new DocumentFormat.OpenXml.Wordprocessing.Body());
                VbaProjectPart part = main.AddNewPart<VbaProjectPart>();
                using (MemoryStream input = new MemoryStream(original)) part.FeedData(input);
                OpenXmlPart source = part;
                if (nested) {
                    source = part.AddExtendedPart("urn:officeimo:opaque", "application/octet-stream", "bin", "opaque");
                    using MemoryStream input = new MemoryStream(new byte[] { 1 }); source.FeedData(input);
                }
                sourceUri = source.Uri;
            }
            storage.Position = 0;
            using (Package package = Package.Open(storage, FileMode.Open, FileAccess.ReadWrite)) {
                Uri mediaUri = new Uri("/word/media/recovery.bin", UriKind.Relative);
                PackagePart media = package.CreatePart(mediaUri, "application/octet-stream");
                using (Stream output = media.GetStream()) output.Write(new byte[128], 0, 128);
                package.GetPart(sourceUri).CreateRelationship(PackUriHelper.GetRelativeUri(sourceUri, mediaUri), TargetMode.Internal,
                    "http://schemas.microsoft.com/office/2007/relationships/media", "media");
            }
            storage.Position = 0;

            using WordDocument word = WordDocument.Load(storage);
            project.SetModuleSource("Helpers", "'replacement");
            Assert.Throws<InvalidDataException>(() => word.VbaProject(project));
            Assert.Equal(original, word.GetVbaProjectBytes()!);

            using MemoryStream saved = new MemoryStream(word.ToBytes());
            using Package reopened = Package.Open(saved, FileMode.Open, FileAccess.Read);
            Assert.Equal("media", Assert.Single(reopened.GetPart(sourceUri).GetRelationships()).Id);
        }

        [Fact]
        public void ApplyingIdenticalWordSourceCompletesMissingSupplementalData() {
            string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-vba-data-" + Guid.NewGuid().ToString("N") + ".docm");
            try {
                OfficeVbaProject project = OfficeVbaProject.Create();
                project.AddDocumentModuleWithIdentity("ThisDocument", "", "1Normal.ThisDocument");
                byte[] bytes = project.Write().ToBytes();
                using (WordDocument word = WordDocument.Create(path)) {
                    word.SetVbaProjectBytes(bytes);
                    word.VbaProject(OfficeVbaProject.Load(bytes));
                    Assert.Equal(bytes, word.GetVbaProjectBytes()!);
                    word.Save();
                }
                using WordprocessingDocument package = WordprocessingDocument.Open(path, false);
                Assert.NotNull(package.MainDocumentPart!.VbaProjectPart!.VbaDataPart?.VbaSuppData);
            } finally { if (File.Exists(path)) File.Delete(path); }
        }

        [Fact]
        public void ApplyingIdenticalExcelSourceCompletesMissingWorkbookCodeName() {
            string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-vba-code-" + Guid.NewGuid().ToString("N") + ".xlsm");
            try {
                OfficeVbaProject project = OfficeVbaProject.Create();
                project.AddDocumentModule("OwnedWorkbook", "", new Guid("00020819-0000-0000-C000-000000000046"));
                byte[] bytes = project.Write().ToBytes();
                using (ExcelDocument excel = ExcelDocument.Create(path)) {
                    excel.AddSheet("Data"); excel.SetVbaProjectBytes(bytes);
                    excel.VbaProject(OfficeVbaProject.Load(bytes)); excel.Save();
                }
                using SpreadsheetDocument package = SpreadsheetDocument.Open(path, false);
                Assert.Equal("OwnedWorkbook", package.WorkbookPart!.Workbook!.GetFirstChild<WorkbookProperties>()?.CodeName?.Value);
            } finally { if (File.Exists(path)) File.Delete(path); }
        }

        private static IDisposable CreateWithProject(string host, OfficeVbaProject project, out Func<byte[]> extract, out Action<Stream> save) {
            switch (host) {
                case "word": {
                    WordDocument document = WordDocument.Create();
                    document.VbaProject(project);
                    extract = () => document.GetVbaProjectBytes()!;
                    save = stream => document.Save(stream);
                    return document;
                }
                case "excel": {
                    ExcelDocument document = ExcelDocument.Create();
                    document.AddSheet("Data");
                    document.VbaProject(project);
                    extract = () => document.GetVbaProjectBytes()!;
                    save = stream => document.Save(stream);
                    return document;
                }
                default: {
                    PowerPointDocument document = PowerPointDocument.Create();
                    document.VbaProject(project);
                    extract = () => document.GetVbaProjectBytes()!;
                    save = stream => document.Save(stream, new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });
                    return document;
                }
            }
        }

        private static byte[] ReadSavedProject(string host, Stream saved) {
            switch (host) {
                case "word": { using WordDocument document = WordDocument.Load(saved); return document.GetVbaProjectBytes()!; }
                case "excel": { using ExcelDocument document = ExcelDocument.Load(saved); return document.GetVbaProjectBytes()!; }
                default: { using PowerPointDocument document = PowerPointDocument.Load(saved); return document.GetVbaProjectBytes()!; }
            }
        }

        // Writes through to memory until the named ZIP member's local header has been written, then fails once.
        private sealed class FailOnMemberStream : MemoryStream {
            private readonly byte[] _name;
            internal FailOnMemberStream(string memberName) => _name = Encoding.ASCII.GetBytes(memberName);
            internal bool Failed { get; private set; }
#if NET
            public override void Write(ReadOnlySpan<byte> buffer) => Write(buffer.ToArray(), 0, buffer.Length);
#endif
            public override void Write(byte[] buffer, int offset, int count) {
                long start = Position;
                base.Write(buffer, offset, count);
                if (Failed) return;
                long from = Math.Max(0, start - _name.Length);
                int index = GetBuffer().AsSpan((int)from, (int)(Position - from)).IndexOf(_name);
                if (index < 0) return;
                Failed = true;
                SetLength(from + index + _name.Length);
                throw new IOException("Synthetic storage failure while writing " + Encoding.ASCII.GetString(_name) + ".");
            }
            public override void WriteByte(byte value) => Write(new[] { value }, 0, 1);
        }
    }
}
