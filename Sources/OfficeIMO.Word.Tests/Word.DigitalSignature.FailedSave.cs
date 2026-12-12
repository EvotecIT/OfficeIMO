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

        private byte[] CreateSignedDocument() {
            string path = Path.Combine(_directoryWithFiles, Guid.NewGuid() + ".docx");
            using (WordDocument document = WordDocument.Create(path)) {
                document.AddParagraph("Signed");
                document.Save();
            }
            AddDigitalSignatureMetadata(path, CreateSignatureXml(), signatureCount: 2);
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
