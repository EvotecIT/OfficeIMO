using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography.X509Certificates;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotIncludesPendingBinaryFeedData() {
            string filePath = CreateSignedDocumentWithImagePart("WordDigitalSignaturePendingBinaryFeedData.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            WordPartView imagePart = Assert.Single(WordPackageXml.Parts(loaded, WordPackageView.ImageRelationshipType));
            WordPackageXml.Replace(imagePart, new byte[] { 9, 8, 7, 6, 5 });

            AssertLivePackageSignatureInvalid(loaded);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotPreservesLexicalXmlEdits() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureLexicalXmlEdit.docx");
            const string proofNamespace = "urn:officeimo:signature-snapshot-proof";
            using (WordDocument document = WordDocument.Create(filePath)) {
                WordParagraph paragraph = document.AddParagraph("Signed lexical XML");
                paragraph.Edit(markup => {
                    markup.SetAttribute(new OpenXmlAttribute("proof", "first", proofNamespace, "1"));
                    markup.SetAttribute(new OpenXmlAttribute("proof", "second", proofNamespace, "2"));
                });
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);

            using WordDocument loaded = WordDocument.Load(filePath);
            var options = new WordSignatureValidationOptions();
            options.CertificateValidation.ChainEvaluator = static (_, _) => true;

            WordSignatureValidationReport unchanged = loaded.ValidateSignatures(SecurityProvider, options);
            Assert.True(
                unchanged.SignedPartDigestStatus == WordSignatureValidationState.Passed,
                string.Join(System.Environment.NewLine, unchanged.Findings));

            WordPartXml.EditBody(loaded, body => {
                DocumentFormat.OpenXml.Wordprocessing.Paragraph paragraphRoot = body.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>()
                    .First(paragraph => paragraph.InnerText == "Signed lexical XML");
                paragraphRoot.RemoveAttribute("first", proofNamespace);
                paragraphRoot.SetAttribute(new OpenXmlAttribute("proof", "first", proofNamespace, "1"));
            });

            AssertLivePackageSignatureInvalid(loaded);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotIncludesPendingDataPartFeedData() {
            string filePath = CreateSignedDocumentWithMediaDataPart("WordDigitalSignaturePendingDataPartFeedData.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            MediaDataPart mediaDataPart = Assert.Single(loaded._wordprocessingDocument.DataParts.Cast<MediaDataPart>());
            using (var replacement = new MemoryStream(new byte[] { 9, 8, 7, 6, 5 })) {
                mediaDataPart.FeedData(replacement);
            }

            AssertLivePackageSignatureInvalid(loaded);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotIncludesPendingDataPartAddition() {
            string filePath = CreateSignedDocument("WordDigitalSignaturePendingDataPartAddition.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            MediaDataPart mediaDataPart = loaded._wordprocessingDocument.CreateMediaDataPart(MediaDataPartType.MpegVideo);
            using (var content = new MemoryStream(new byte[] { 1, 3, 5, 7, 9 })) {
                mediaDataPart.FeedData(content);
            }
            VideoReferenceRelationship relationship = loaded._wordprocessingDocument.MainDocumentPart!
                .AddVideoReferenceRelationship(mediaDataPart);

            byte[] snapshot = CreateValidationSnapshot(loaded);
            using var archive = new ZipArchive(new MemoryStream(snapshot), ZipArchiveMode.Read);
            ZipArchiveEntry? mediaEntry = archive.GetEntry(mediaDataPart.Uri.ToString().TrimStart('/'));
            Assert.NotNull(mediaEntry);
            using (Stream media = mediaEntry!.Open()) {
                using var copied = new MemoryStream();
                media.CopyTo(copied);
                Assert.Equal(new byte[] { 1, 3, 5, 7, 9 }, copied.ToArray());
            }
            using Stream relationships = archive.GetEntry("word/_rels/document.xml.rels")!.Open();
            XDocument relationshipDocument = XDocument.Load(relationships);
            Assert.Contains(relationshipDocument.Root!.Elements(), element =>
                string.Equals(element.Attribute("Id")?.Value, relationship.Id, System.StringComparison.Ordinal));
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotIncludesPendingDataPartRemoval() {
            string filePath = CreateSignedDocumentWithMediaDataPart("WordDigitalSignaturePendingDataPartRemoval.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            MediaDataPart mediaDataPart = Assert.Single(loaded._wordprocessingDocument.DataParts.Cast<MediaDataPart>());
            DataPartReferenceRelationship relationship = Assert.Single(
                loaded._wordprocessingDocument.MainDocumentPart!.DataPartReferenceRelationships);
            loaded._wordprocessingDocument.MainDocumentPart.DeleteReferenceRelationship(relationship);
            loaded._wordprocessingDocument.DeletePart(mediaDataPart);

            AssertLivePackageSignatureInvalid(loaded);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotIncludesPendingPartAddition() {
            string filePath = CreateSignedDocument("WordDigitalSignaturePendingPartAddition.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            (WordPartView imagePart, string relationshipId) = WordPackageXml.AddPart(loaded, WordPackageXml.Main(loaded).PartName,
                WordPackageView.ImageRelationshipType, "image/png", "/word/media/pending.png", new byte[] { 1, 3, 5, 7, 9 });

            byte[] snapshot = CreateValidationSnapshot(loaded);
            using var archive = new ZipArchive(new MemoryStream(snapshot), ZipArchiveMode.Read);
            Assert.NotNull(archive.GetEntry(imagePart.PartName.TrimStart('/')));
            using Stream relationships = archive.GetEntry("word/_rels/document.xml.rels")!.Open();
            XDocument relationshipDocument = XDocument.Load(relationships);
            Assert.Contains(relationshipDocument.Root!.Elements(), element =>
                string.Equals(element.Attribute("Id")?.Value, relationshipId, System.StringComparison.Ordinal));
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotBoundsAggregateRetainedPayloads() {
            string filePath = CreateSignedDocument("WordDigitalSignaturePendingAggregatePayloadLimit.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            for (int index = 0; index < 2; index++) {
                MediaDataPart mediaDataPart = loaded._wordprocessingDocument.CreateMediaDataPart(MediaDataPartType.MpegVideo);
                using var content = new MemoryStream(Enumerable.Repeat((byte)(index + 1), 80).ToArray());
                mediaDataPart.FeedData(content);
                loaded._wordprocessingDocument.MainDocumentPart!.AddVideoReferenceRelationship(mediaDataPart);
            }

            WordSignatureValidationReport validation = loaded.ValidateSignatures(SecurityProvider, new WordSignatureValidationOptions {
                MaxPartBytes = 1024 * 1024,
                MaxTotalDigestBytes = 128
            });

            Assert.Contains(validation.Diagnostics, finding =>
                finding.Code == "signature-resource-limit-exceeded" &&
                finding.Message.Contains("aggregate validation-snapshot retention limit", StringComparison.OrdinalIgnoreCase));
        }

        private static byte[] CreateValidationSnapshot(WordDocument document) => document._ownedModel is { } model
            ? (byte[])typeof(WordDocument)
                .GetMethod("CreateOwnedSignatureValidationSnapshot", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(document, new object[] { model, new WordSignatureValidationOptions() })!
            : (byte[])typeof(WordDocument)
                .GetMethod("CreateSignatureValidationSnapshot", BindingFlags.Instance | BindingFlags.NonPublic)!
                .Invoke(document, new object[] { new WordSignatureValidationOptions() })!;

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotIncludesPendingPartRemoval() {
            string filePath = CreateSignedDocumentWithImagePart("WordDigitalSignaturePendingPartRemoval.docx");
            using WordDocument loaded = WordDocument.Load(filePath);
            WordPackageXml.DeletePart(loaded, Assert.Single(WordPackageXml.Parts(loaded, WordPackageView.ImageRelationshipType)));

            AssertLivePackageSignatureInvalid(loaded);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationSnapshotRemovesRelationshipsOwnedByRemovedPart() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignaturePendingOwnedRelationshipRemoval.docx");
            string relationshipEntryName;
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed relationship owner");
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                ImagePart imagePart = package.MainDocumentPart!.AddImagePart(ImagePartType.Png);
                using var content = new MemoryStream(new byte[] { 1, 2, 3, 4, 5 });
                imagePart.FeedData(content);
                imagePart.AddExternalRelationship(
                    "urn:officeimo:signature-snapshot-proof",
                    new Uri("https://example.test/owned-relationship"));
                string partEntryName = imagePart.Uri.ToString().TrimStart('/');
                int separator = partEntryName.LastIndexOf('/');
                relationshipEntryName = partEntryName.Substring(0, separator + 1) +
                    "_rels/" + partEntryName.Substring(separator + 1) + ".rels";
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);

            using WordDocument loaded = WordDocument.Load(filePath);
            WordPackageXml.DeletePart(loaded, Assert.Single(WordPackageXml.Parts(loaded, WordPackageView.ImageRelationshipType)));

            byte[] snapshot = CreateValidationSnapshot(loaded);
            using var archive = new ZipArchive(new MemoryStream(snapshot), ZipArchiveMode.Read);
            Assert.Null(archive.GetEntry(relationshipEntryName));
        }

        [Fact]
        public void Test_DigitalSignature_PartLimitIsIndeterminateRatherThanFailedDigest() {
            string filePath = CreateSignedDocument("WordDigitalSignaturePartLimitStatus.docx");
            const string partUri = "/word/document.xml";
            string digest = ComputePackagePartSha256Digest(filePath, partUri);
            XNamespace ds = "http://www.w3.org/2000/09/xmldsig#";
            var reference = new XElement(ds + "Reference",
                new XAttribute(
                    "URI",
                    partUri + "?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml"),
                new XElement(ds + "DigestMethod",
                    new XAttribute("Algorithm", "http://www.w3.org/2001/04/xmlenc#sha256")),
                new XElement(ds + "DigestValue", digest));
            using var archive = new OfficePackageSignatureArchive(File.ReadAllBytes(filePath));

            OfficePackageDigestResult result = archive.VerifyReference(reference, maxPartBytes: 16);

            Assert.Equal(OfficeIMO.Security.OfficePackageSignatureValidationState.Unsupported, result.Status);
            Assert.Contains("byte limit", result.Detail, System.StringComparison.OrdinalIgnoreCase);
        }

        private string CreateSignedDocument(string fileName) {
            string filePath = Path.Combine(_directoryWithFiles, fileName);
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed validation snapshot");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            WordPackageSigningResult signing = WordDocument.SignPackage(filePath, SecurityProvider, certificate);
            Assert.True(signing.Succeeded, string.Join(System.Environment.NewLine, signing.Details));
            return filePath;
        }

        private string CreateSignedDocumentWithImagePart(string fileName) {
            string filePath = Path.Combine(_directoryWithFiles, fileName);
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed validation snapshot with binary part");
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                ImagePart imagePart = package.MainDocumentPart!.AddImagePart(ImagePartType.Png);
                using var content = new MemoryStream(new byte[] { 1, 2, 3, 4, 5 });
                imagePart.FeedData(content);
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            WordPackageSigningResult signing = WordDocument.SignPackage(filePath, SecurityProvider, certificate);
            Assert.True(signing.Succeeded, string.Join(System.Environment.NewLine, signing.Details));
            return filePath;
        }

        private string CreateSignedDocumentWithMediaDataPart(string fileName) {
            string filePath = Path.Combine(_directoryWithFiles, fileName);
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed validation snapshot with media data part");
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                MediaDataPart mediaDataPart = package.CreateMediaDataPart(MediaDataPartType.MpegVideo);
                using var content = new MemoryStream(new byte[] { 1, 2, 3, 4, 5 });
                mediaDataPart.FeedData(content);
                package.MainDocumentPart!.AddVideoReferenceRelationship(mediaDataPart);
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            WordPackageSigningResult signing = WordDocument.SignPackage(filePath, SecurityProvider, certificate);
            Assert.True(signing.Succeeded, string.Join(System.Environment.NewLine, signing.Details));
            return filePath;
        }

        private static void AssertLivePackageSignatureInvalid(WordDocument document) {
            var options = new WordSignatureValidationOptions();
            options.CertificateValidation.ChainEvaluator = static (_, _) => true;
            WordSignatureValidationReport validation = document.ValidateSignatures(SecurityProvider, options);

            Assert.NotEqual(WordSignatureValidationState.Passed, validation.SignedPartDigestStatus);
            Assert.False(validation.IsValidUnderPolicy);
            Assert.False(Assert.Single(validation.Signatures).IsValidUnderPolicy);
        }
    }
}
