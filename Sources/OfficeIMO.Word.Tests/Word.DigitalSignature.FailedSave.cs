using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("stream")]
        [InlineData("cancelled")]
        [InlineData("encrypted")]
        [InlineData("limit")]
        [InlineData("path")]
        public async Task FailedSave_KeepsTheSignaturesItWasAskedToRemove(string save) {
            byte[] signed = CreateSignedDocument();
            using WordDocument document = WordDocument.Load(new MemoryStream(signed));
            document.AddParagraph("Edited after signing");
            WordSaveOptions Policy(OfficeSignatureMutationPolicy policy) => new() { SignatureMutationPolicy = policy };
            WordSaveOptions remove = Policy(OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures);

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
                    Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.ExportFlatOpc(remove)).LimitName);
                    Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.Save(new MemoryStream(), remove)).LimitName);
                    remove.MaxOutputBytes = long.MaxValue;
                    break;
                case "encrypted":
                    remove.Password = "password";
                    Assert.Throws<IOException>(() => document.Save(new RejectingStream(new IOException("Full")), remove));
                    remove.Password = null;
                    break;
                case "path":
                    // The file commit can't replace a directory, and it runs after the document was encoded.
                    string directory = Path.Combine(_directoryWithFiles, "FailedSignatureSave.docx");
                    Directory.CreateDirectory(directory);
                    Assert.ThrowsAny<Exception>(() => document.Save(directory, remove));
                    break;
            }

            Assert.Throws<WordSignatureSavePolicyException>(() => document.ToBytes());
            byte[] kept = document.ToBytes(Policy(OfficeSignatureMutationPolicy.PreserveSignatureMarkup));
            Assert.Equal(SignatureMarkup(signed), SignatureMarkup(kept));
            Assert.True(WordDocument.Load(new MemoryStream(kept)).InspectSignatures().HasApplicationSignatureMetadata);
            Assert.Empty(SignatureMarkup(document.ToBytes(remove)));
        }

        [Fact]
        public void FailedSave_KeepsSignaturesAndAPropertiesPartThatTookTheirRelationshipId() {
            // The origin gets the id the package hands out next once the origin is removed.
            using WordDocument document = WordDocument.Load(new MemoryStream(CreateSignedDocument(originTakesLastId: true)));
            document.CustomProperties.Set("Stage", new OfficeCustomProperty("Draft"));
            var remove = new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures };
            Assert.Throws<IOException>(() => document.Save(new RejectingStream(new IOException("Full")), remove));

            Assert.Throws<WordSignatureSavePolicyException>(() => document.ToBytes());
            byte[] kept = document.ToBytes(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup });
            using WordDocument reopened = WordDocument.Load(new MemoryStream(kept));
            using (var archive = new ZipArchive(new MemoryStream(kept), ZipArchiveMode.Read))
            using (var reader = new StreamReader(archive.GetEntry("_rels/.rels")!.Open()))
                Assert.Contains("digital-signature/origin", reader.ReadToEnd());
            Assert.Equal("Draft", reopened.CustomProperties["Stage"].Text);
        }

        private byte[] CreateSignedDocument(bool originTakesLastId = false) {
            string path = Path.Combine(_directoryWithFiles, Guid.NewGuid() + ".docx");
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Signed");
                document.Save();
            }
            if (originTakesLastId) {
                using WordprocessingDocument package = WordprocessingDocument.Open(path, true);
                package.ChangeIdOfPart(package.AddDigitalSignatureOriginPart(), "rId" + package.Parts.Count());
                using var signature = new MemoryStream(CreateSignatureXml());
                package.DigitalSignatureOriginPart!.AddNewPart<XmlSignaturePart>().FeedData(signature);
            } else {
                AddDigitalSignatureMetadata(path, CreateSignatureXml(), signatureCount: 2);
            }
            return File.ReadAllBytes(path);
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
