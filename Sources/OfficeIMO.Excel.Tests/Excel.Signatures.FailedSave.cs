using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("stream")]
        [InlineData("cancelled")]
        [InlineData("encrypted")]
        [InlineData("limit")]
        [InlineData("xls")]
        [InlineData("path")]
        public async Task FailedSave_KeepsTheSignaturesItWasAskedToRemove(string save) {
            byte[] signed = CreateSignedWorkbook();
            using ExcelDocument document = ExcelDocument.Load(new MemoryStream(signed));
            document["Signed"].Cell(3, 1).Value("Edited after signing");
            ExcelSaveOptions Policy(OfficeSignatureMutationPolicy policy) => new() { SignatureMutationPolicy = policy };
            ExcelSaveOptions remove = Policy(OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures);

            switch (save) {
                case "stream":
                    Assert.Throws<IOException>(() => document.Save(new RejectingStream(new IOException("Full")), remove));
                    break;
                case "cancelled":
                    await Assert.ThrowsAsync<OperationCanceledException>(() => document.SaveAsync(new RejectingStream(new OperationCanceledException()), remove));
                    break;
                case "limit":
                    remove.MaxOutputBytes = 1;
                    Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ToBytes(remove)).LimitName);
                    Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(new MemoryStream(), remove)).LimitName);
                    remove.MaxOutputBytes = long.MaxValue;
                    break;
                case "encrypted":
                    remove.Password = "password";
                    Assert.Throws<IOException>(() => document.Save(new RejectingStream(new IOException("Full")), remove));
                    remove.Password = null;
                    break;
                case "xls":
                    remove.Format = ExcelFileFormat.Xls;
                    Assert.Throws<IOException>(() => document.Save(new RejectingStream(new IOException("Full")), remove));
                    remove.Format = ExcelFileFormat.Xlsx;
                    break;
                case "path":
                    // The file commit can't replace a directory, and it runs after the document was encoded.
                    string directory = Path.Combine(_directoryWithFiles, "FailedSignatureSave.xlsx");
                    Directory.CreateDirectory(directory);
                    Assert.ThrowsAny<Exception>(() => document.Save(directory, remove));
                    break;
            }

            Assert.Throws<ExcelSignedWorkbookMutationException>(() => document.ToBytes());
            byte[] kept = document.ToBytes(Policy(OfficeSignatureMutationPolicy.PreserveSignatureMarkup));
            Assert.Equal(SignatureMarkup(signed), SignatureMarkup(kept));
            Assert.True(ExcelDocument.Load(new MemoryStream(kept)).InspectSignatures().HasApplicationSignatureMetadata);
            document["Signed"].Cell(4, 1).Value("Edited again");
            Assert.Empty(SignatureMarkup(document.ToBytes(remove)));
        }

        private static byte[] CreateSignedWorkbook() {
            using var package = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Create()) {
                document.AddSheet("Signed").Cell(1, 1).Value("Status");
                document.Save(package);
            }
            using (SpreadsheetDocument spreadsheet = SpreadsheetDocument.Open(package, true)) {
                XmlSignaturePart signature = spreadsheet.AddDigitalSignatureOriginPart().AddNewPart<XmlSignaturePart>();
                signature.FeedData(new MemoryStream("<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo /></Signature>"u8.ToArray()));
                ExtendedFilePropertiesPart application = spreadsheet.ExtendedFilePropertiesPart ?? spreadsheet.AddExtendedFilePropertiesPart();
                application.Properties ??= new DocumentFormat.OpenXml.ExtendedProperties.Properties();
                application.Properties.DigitalSignature = new DocumentFormat.OpenXml.ExtendedProperties.DigitalSignature();
            }
            return package.ToArray();
        }

        // Fails each write after the document was encoded, or cancels it, as a full disk or a cancelled upload does.
        private sealed class RejectingStream : MemoryStream {
            private readonly Exception _failure;
            internal RejectingStream(Exception failure) => _failure = failure;
            public override void Write(byte[] buffer, int offset, int count) => throw _failure;
            public override void WriteByte(byte value) => throw _failure;
            public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) => Task.FromException(_failure);
#if !NETFRAMEWORK
            public override void Write(ReadOnlySpan<byte> buffer) => throw _failure;
            public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default) => new(Task.FromException(_failure));
#endif
        }

        private static string[] SignatureMarkup(byte[] package) {
            using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
            return archive.Entries.Where(entry => entry.FullName.Contains("_xmlsignatures") || entry.FullName.Contains("origin.sigs"))
                .Select(entry => {
                    using var reader = new StreamReader(entry.Open());
                    return entry.FullName + ":" + reader.ReadToEnd();
                }).OrderBy(text => text, StringComparer.Ordinal).ToArray();
        }
    }
}
