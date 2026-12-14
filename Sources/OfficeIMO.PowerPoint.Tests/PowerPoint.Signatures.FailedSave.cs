using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointFailedSignatureSaveTests {
        [Theory]
        [InlineData("stream")]
        [InlineData("cancelled")]
        [InlineData("encrypted")]
        [InlineData("limit")]
        public async Task FailedSave_KeepsTheSignaturesItWasAskedToRemove(string save) {
            byte[] signed = CreateSignedPresentation();
            using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(signed));
            document.Slides[0].AddTextBox("Edited after signing");
            PowerPointSaveOptions Policy(OfficeSignatureMutationPolicy policy) => new() { SignatureMutationPolicy = policy };
            PowerPointSaveOptions remove = Policy(OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures);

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
            }

            Assert.Throws<PowerPointSignedDocumentMutationException>(() => document.ToBytes());
            byte[] kept = document.ToBytes(Policy(OfficeSignatureMutationPolicy.PreserveSignatureMarkup));
            Assert.Equal(SignatureMarkup(signed), SignatureMarkup(kept));
            Assert.True(PowerPointDocument.Load(new MemoryStream(kept)).InspectSignatures().HasSignatureMetadata);
            Assert.Empty(SignatureMarkup(document.ToBytes(remove)));
        }

        private static byte[] CreateSignedPresentation() {
            using var package = new MemoryStream();
            using (PowerPointDocument presentation = PowerPointDocument.Create()) {
                presentation.AddSlide().AddTitle("Signed");
                presentation.Save(package);
            }
            using (PresentationDocument document = PresentationDocument.Open(package, true)) {
                XmlSignaturePart signature = document.AddDigitalSignatureOriginPart().AddNewPart<XmlSignaturePart>();
                signature.FeedData(new MemoryStream("<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo /></Signature>"u8.ToArray()));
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
