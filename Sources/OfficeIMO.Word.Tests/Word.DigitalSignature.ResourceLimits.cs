using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Security;
using OfficeIMO.Word;
using System.IO.Compression;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Xunit;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_DigitalSignature_StopsAtPartCountBeforeIndexingMembers() {
            using var packageStream = new MemoryStream();
            using (var archive = new ZipArchive(packageStream, ZipArchiveMode.Create, leaveOpen: true)) {
                archive.CreateEntry("[Content_Types].xml");
                archive.CreateEntry("first.bin");
                archive.CreateEntry("first.bin");
            }

            Assert.Throws<OfficePackageSignatureResourceLimitException>(() =>
                new OfficePackageSignatureArchive(packageStream.ToArray(), maxParts: 1, maxPartBytes: 4096));
        }

        [Fact]
        public void Test_DigitalSignature_BoundsContentTypesBeforeParsing() {
            using var packageStream = new MemoryStream();
            using (var archive = new ZipArchive(packageStream, ZipArchiveMode.Create, leaveOpen: true)) {
                ZipArchiveEntry contentTypes = archive.CreateEntry("[Content_Types].xml", CompressionLevel.Optimal);
                using var writer = new StreamWriter(contentTypes.Open(), Encoding.UTF8);
                writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
                writer.Write(new string(' ', 4096));
                writer.Write("</Types>");
            }

            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() =>
                new OfficePackageSignatureArchive(packageStream.ToArray(), maxParts: 10, maxPartBytes: 1024));
        }

        [Theory]
        [InlineData("sigs")]
        [InlineData("%73igs")]
        public void Test_DigitalSignature_RemovalKeepsCertificateReferencedByAnotherPart(string originExtension) {
            const string origin = "/_xmlsignatures/origin.sigs";
            const string signature = "/_xmlsignatures/sig.xml";
            const string certificate = "/_xmlsignatures/key.cer";
            const string custom = "/custom.bin";
            const string signatureRelationships = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/";
            using var package = OfficeOpcEditablePackage.Create();
            package.AddDefaultContentType("sigs", "application/vnd.openxmlformats-package.digital-signature-origin");
            package.CreateBinaryPart(origin, null, Array.Empty<byte>());
            package.CreateBinaryPart(signature, OfficeOpcContentTypes.DigitalSignatureXmlSignature, Array.Empty<byte>());
            package.CreateBinaryPart(certificate, "application/vnd.openxmlformats-package.digital-signature-certificate", new byte[] { 12, 34 });
            package.CreateBinaryPart(custom, "application/octet-stream", Array.Empty<byte>());
            package.AddRelationship(null, signatureRelationships + "origin", "_xmlsignatures/origin." + originExtension);
            package.AddRelationship(null, "urn:officeimo:test:custom", "custom.bin");
            package.AddRelationship(origin, signatureRelationships + "signature", "sig.xml");
            package.AddRelationship(signature, signatureRelationships + "certificate", "key.cer");
            string sharedId = package.AddRelationship(custom, "urn:officeimo:test:certificate", "_xmlsignatures/%6Bey.cer");

            Assert.True(WordPackageSignatureMarkup.Remove(package));

            Assert.False(package.PartExists(origin));
            Assert.False(package.PartExists(signature));
            Assert.Equal(new byte[] { 12, 34 }, package.ReadPartBytes(certificate));
            Assert.Equal("/_xmlsignatures/%6Bey.cer", package.GetRelationshipTarget(custom, sharedId));
        }

        [Fact]
        public void Test_DigitalSignature_SigningRejectsPackagePartLimitBeforeOpenXmlParsing() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignaturePreOpenPartLimit.docx");
            using (var archive = ZipFile.Open(filePath, ZipArchiveMode.Create)) {
                archive.CreateEntry("[Content_Types].xml");
                archive.CreateEntry("extra.bin");
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();

            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                signer,
                new OfficePackageSigningOptions { MaxPackageParts = 1 });

            Assert.False(result.Succeeded);
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_ValidationRejectsPackageOverByteLimitBeforeReading() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignaturePackageByteLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph(new string('x', 4096));
                document.Save();
            }
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxPackageBytes = new FileInfo(filePath).Length - 1;

            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordDocument.ValidateSignatures(filePath, SecurityProvider, options));
            using FileStream stream = File.OpenRead(filePath);
            Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => WordDocument.ValidateSignatures(stream, SecurityProvider, options));
        }

        [Fact]
        public void Test_DigitalSignature_DeduplicatesAdditionalCertificatesBeforeWriting() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureDuplicateCertificates.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Duplicate signing certificates");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            using X509Certificate2 additional = CreateSelfSignedSigningCertificate("CN=OfficeIMO Duplicate Additional Certificate");
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                signer,
                new OfficePackageSigningOptions {
                    AdditionalCertificates = Enumerable.Repeat(additional, 64).ToArray(),
                    MaxCertificates = 2
                });

            Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Details));
            var options = new OfficePackageSignatureValidationOptions { ValidateCertificateTrust = false };
            options.Inspection.MaxCertificates = 2;
            Assert.True(WordDocument.ValidateSignatures(filePath, SecurityProvider, options).IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_UsesBoundedCallerCertificateAsCryptographicCandidate() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCallerCertificate.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Caller-supplied signer certificate");
                document.Save();
            }
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);

            using (FileStream packageStream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite))
            using (var archive = new ZipArchive(packageStream, ZipArchiveMode.Update)) {
                ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                    entry.FullName.StartsWith("_xmlsignatures/sig", StringComparison.OrdinalIgnoreCase) &&
                    entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase));
                string entryName = signatureEntry.FullName;
                string signatureXml;
                using (var reader = new StreamReader(signatureEntry.Open(), Encoding.UTF8, true)) {
                    signatureXml = reader.ReadToEnd();
                }
                string withoutCertificate = System.Text.RegularExpressions.Regex.Replace(
                    signatureXml,
                    "<KeyInfo>.*?</KeyInfo>",
                    string.Empty,
                    System.Text.RegularExpressions.RegexOptions.Singleline);
                Assert.NotEqual(signatureXml, withoutCertificate);
                signatureEntry.Delete();
                ZipArchiveEntry replacement = archive.CreateEntry(entryName, CompressionLevel.Optimal);
                using Stream output = replacement.Open();
                byte[] bytes = Encoding.UTF8.GetBytes(withoutCertificate);
                output.Write(bytes, 0, bytes.Length);
            }

            OfficePackageSignatureValidationReport missing = WordDocument.ValidateSignatures(filePath, SecurityProvider);
            using X509Certificate2 unrelated = CreateSelfSignedSigningCertificate(
                "CN=OfficeIMO Unrelated Caller Certificate");
            var boundedOptions = new OfficePackageSignatureValidationOptions();
            boundedOptions.Inspection.MaxCertificates = 1;
            boundedOptions.CertificateValidation.ExtraCertificates.Add(unrelated);
            boundedOptions.CertificateValidation.ExtraCertificates.Add(signer);
            OfficePackageSignatureValidationReport bounded = WordDocument.ValidateSignatures(filePath, SecurityProvider, boundedOptions);
            var options = new OfficePackageSignatureValidationOptions();
            options.CertificateValidation.ValidateChain = false;
            options.CertificateValidation.ExtraCertificates.Add(signer);
            OfficePackageSignatureValidationReport supplied = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            Assert.Contains(Assert.Single(missing.Signatures).Findings, finding => finding.Code == "OpcSignerCertificateMissing");
            OfficePackageSignaturePartValidationResult boundedSignature = Assert.Single(bounded.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, boundedSignature.CryptographicStatus);
            Assert.Contains(boundedSignature.Findings, finding => finding.Code == "OpcSignatureValidationFailed");
            OfficePackageSignaturePartValidationResult suppliedSignature = Assert.Single(supplied.Signatures);
            Assert.True(
                suppliedSignature.CryptographicStatus == OfficePackageSignatureValidationState.Passed,
                string.Join(" | ", suppliedSignature.Findings.Select(finding =>
                    finding.Code + ": " + finding.Message)));
            Assert.DoesNotContain(suppliedSignature.Findings, finding => finding.Code == "OpcSignerCertificateMissing");
        }

        [Fact]
        public void Test_DigitalSignature_RejectsGeneratedSignatureOutsideConfiguredLimitAtomically() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureGeneratedXmlLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Generated signature XML limit");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions { MaxSignatureBytes = 512 });

            Assert.False(result.Succeeded);
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_BoundsAggregateLocalReferenceDigestWork() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureLocalReferenceDigestBudget.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Local SignedInfo reference work budget");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            string encodedCertificate = Convert.ToBase64String(certificate.Export(X509ContentType.Cert));
            string digest = "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue>";
            string reference = "<Reference URI=\"#payload\">" + digest + "</Reference>";
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><CanonicalizationMethod Algorithm=\"http://www.w3.org/TR/2001/REC-xml-c14n-20010315\" />" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                reference + reference + "</SignedInfo>" +
                "<SignatureValue>AA==</SignatureValue>" +
                "<KeyInfo><X509Data><X509Certificate>" + encodedCertificate + "</X509Certificate></X509Data></KeyInfo>" +
                "<Object Id=\"payload\">" + new string('x', 16384) + "</Object></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);
            long inspectionBytes = SignatureInspectionBytes(filePath, signatureBytes);
            var boundedOptions = new OfficePackageSignatureValidationOptions();
            boundedOptions.Inspection.MaxTotalDigestBytes = inspectionBytes + 1024;
            var allowedOptions = new OfficePackageSignatureValidationOptions();
            allowedOptions.Inspection.MaxTotalDigestBytes = inspectionBytes + 1024 * 1024;

            OfficePackageSignaturePartValidationResult bounded = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, boundedOptions).Signatures);
            OfficePackageSignaturePartValidationResult allowed = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, allowedOptions).Signatures);

            Assert.Contains(bounded.Findings, finding => finding.Code == "OpcSignatureValidationFailed");
            Assert.DoesNotContain(allowed.Findings, finding => finding.Code == "OpcSignatureValidationFailed");
            Assert.Contains(allowed.Findings, finding => finding.Code == "XmlSignatureInvalid");
        }

        [Fact]
        public void Test_DigitalSignature_BoundsPackageDigestWorkAcrossSignatureParts() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignaturePackageDigestBudget.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph(new string('x', 4096));
                document.Save();
            }

            string documentDigest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            byte[] signatureBytes = CreateSignatureXml(digestValue: documentDigest);
            AddDigitalSignatureMetadata(filePath, signatureBytes, signatureCount: 2);

            long documentPartLength;
            using (ZipArchive archive = ZipFile.OpenRead(filePath)) {
                documentPartLength = archive.GetEntry("word/document.xml")!.Length;
            }
            long firstSignatureWork = SignatureInspectionBytes(filePath, signatureBytes) + documentPartLength;
            var boundedOptions = new OfficePackageSignatureValidationOptions();
            boundedOptions.Inspection.MaxTotalDigestBytes = firstSignatureWork + signatureBytes.LongLength + documentPartLength / 2;
            var allowedOptions = new OfficePackageSignatureValidationOptions();
            allowedOptions.Inspection.MaxTotalDigestBytes = firstSignatureWork + signatureBytes.LongLength + documentPartLength + 4096;

            OfficePackageSignatureInfo bounded = WordDocument.ValidateSignatures(filePath, SecurityProvider, boundedOptions).SignatureInfo;
            OfficePackageSignatureInfo allowed = WordDocument.ValidateSignatures(filePath, SecurityProvider, allowedOptions).SignatureInfo;

            Assert.Equal(2, bounded.SignatureParts.Count);
            Assert.Single(bounded.SignatureParts, part => !part.HasParseError);
            Assert.Single(bounded.SignatureParts, part => part.HasParseError);
            Assert.All(allowed.SignatureParts, part => {
                Assert.False(part.HasParseError);
                Assert.Single(part.SignedReferences);
            });
        }

        [Fact]
        public void Test_DigitalSignature_BoundsTimestampWorkAcrossSignatureParts() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTimestampBudget.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Timestamp validation work budget");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            string encodedCertificate = Convert.ToBase64String(certificate.Export(X509ContentType.Cert));
            const string signatureId = "OfficeIMOTimestampBudget";
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\" Id=\"" + signatureId + "\">" +
                "<SignedInfo><CanonicalizationMethod Algorithm=\"http://www.w3.org/TR/2001/REC-xml-c14n-20010315\" />" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"/word/document.xml?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml\">" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference>" +
                "</SignedInfo>" +
                "<SignatureValue>AA==</SignatureValue>" +
                "<KeyInfo><X509Data><X509Certificate>" + encodedCertificate + "</X509Certificate></X509Data></KeyInfo><Object>" +
                "<xades:QualifyingProperties xmlns:xades=\"http://uri.etsi.org/01903/v1.3.2#\" Target=\"#" + signatureId + "\">" +
                "<xades:UnsignedProperties><xades:UnsignedSignatureProperties><xades:SignatureTimeStamp>" +
                "<xades:EncapsulatedTimeStamp>AA==</xades:EncapsulatedTimeStamp>" +
                "</xades:SignatureTimeStamp></xades:UnsignedSignatureProperties></xades:UnsignedProperties>" +
                "</xades:QualifyingProperties></Object></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes, signatureCount: 2);
            var boundedOptions = new OfficePackageSignatureValidationOptions { MaxTimestampTokens = 1 };
            var allowedOptions = new OfficePackageSignatureValidationOptions { MaxTimestampTokens = 2 };

            OfficePackageSignatureValidationReport bounded = WordDocument.ValidateSignatures(filePath, SecurityProvider, boundedOptions);
            OfficePackageSignatureValidationReport allowed = WordDocument.ValidateSignatures(filePath, SecurityProvider, allowedOptions);

            Assert.Contains(AllSignatureFindings(bounded), finding => finding.Code == "OpcTimestampResourceLimitExceeded");
            Assert.DoesNotContain(AllSignatureFindings(allowed), finding => finding.Code == "OpcTimestampResourceLimitExceeded");
        }

        [Fact]
        public void Test_DigitalSignature_ReportsRelatedCertificateAggregateLimitAsResourceFailure() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureRelatedCertificateBudget.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Related certificate byte budget");
                document.Save();
            }
            AddDigitalSignatureMetadata(filePath, CreateSignatureXml(digestValue: "T2ZmaWNlSU1P"));
            using X509Certificate2 firstCertificate = CreateSelfSignedSigningCertificate("CN=OfficeIMO Related One");
            using X509Certificate2 secondCertificate = CreateSelfSignedSigningCertificate("CN=OfficeIMO Related Two");
            byte[] firstBytes = firstCertificate.Export(X509ContentType.Cert);
            byte[] secondBytes = secondCertificate.Export(X509ContentType.Cert);
            AddRelatedSignatureCertificates(filePath, firstBytes, secondBytes);
            var boundedOptions = new OfficePackageSignatureValidationOptions();
            boundedOptions.Inspection.MaxTotalCertificateBytes = firstBytes.LongLength + 1;
            var allowedOptions = new OfficePackageSignatureValidationOptions();
            allowedOptions.Inspection.MaxTotalCertificateBytes = firstBytes.LongLength + secondBytes.LongLength;

            OfficePackageSignaturePartValidationResult bounded = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, boundedOptions).Signatures);
            OfficePackageSignaturePartInfo allowed = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, allowedOptions).SignatureInfo.SignatureParts);

            Assert.True(bounded.SignaturePart.HasParseError);
            Assert.Contains(bounded.Findings, finding => finding.Code == "OpcSignatureMalformed");
            Assert.False(allowed.HasParseError);
            Assert.Contains(allowed.X509SubjectNames, subject => subject.Contains("OfficeIMO Related Two", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_DigitalSignature_AcceptsWhitespaceWrappedCertificateAtDecodedByteLimit() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureWhitespaceCertificate.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Whitespace-wrapped signer certificate");
                document.Save();
            }
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            byte[] certificateBytes = signer.Export(X509ContentType.Cert);
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            string encodedCertificate = Convert.ToBase64String(certificateBytes);
            string wrappedCertificate = Convert.ToBase64String(
                certificateBytes,
                Base64FormattingOptions.InsertLineBreaks);
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                XmlSignaturePart signaturePart = Assert.Single(package.DigitalSignatureOriginPart!.XmlSignatureParts);
                string signatureXml;
                using (var input = new StreamReader(signaturePart.GetStream(FileMode.Open, FileAccess.Read), Encoding.UTF8)) {
                    signatureXml = input.ReadToEnd();
                }
                Assert.Contains(encodedCertificate, signatureXml, StringComparison.Ordinal);
                using var replacement = new MemoryStream(Encoding.UTF8.GetBytes(
                    signatureXml.Replace(encodedCertificate, wrappedCertificate)));
                signaturePart.FeedData(replacement);
            }

            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxCertificateBytes = certificateBytes.LongLength;
            options.Inspection.MaxTotalCertificateBytes = certificateBytes.LongLength;
            options.CertificateValidation.DisableCertificateDownloads = false;
            options.CertificateValidation.ChainEvaluator = static (_, _) => true;
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.False(signature.SignaturePart.HasParseError);
            Assert.Contains(signature.SignaturePart.X509SubjectNames, subject =>
                subject.Contains("OfficeIMO Package Signing Test", StringComparison.Ordinal));
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.True(validation.IsValidUnderPolicy, DescribeFindings(validation));
        }

        [Fact]
        public void Test_DigitalSignature_BoundsLocalReferenceTransformWork() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureLocalTransformBudget.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Local SignedInfo transform work budget");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            string encodedCertificate = Convert.ToBase64String(certificate.Export(X509ContentType.Cert));
            string transform = "<Transform Algorithm=\"http://www.w3.org/TR/2001/REC-xml-c14n-20010315\" />";
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><CanonicalizationMethod Algorithm=\"http://www.w3.org/TR/2001/REC-xml-c14n-20010315\" />" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"#payload\"><Transforms>" + transform + transform + transform + "</Transforms>" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference>" +
                "</SignedInfo><SignatureValue>AA==</SignatureValue>" +
                "<KeyInfo><X509Data><X509Certificate>" + encodedCertificate + "</X509Certificate></X509Data></KeyInfo>" +
                "<Object Id=\"payload\">" + new string('x', 16384) + "</Object></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxTotalDigestBytes = SignatureInspectionBytes(filePath, signatureBytes) + 20000;

            OfficePackageSignaturePartValidationResult signature = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, options).Signatures);

            Assert.False(signature.SignaturePart.HasParseError);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcSignatureValidationFailed");
        }

        private static long SignatureInspectionBytes(string filePath, byte[] signatureBytes) {
            using ZipArchive archive = ZipFile.OpenRead(filePath);
            return archive.GetEntry("docProps/app.xml")!.Length +
                archive.GetEntry("_rels/.rels")!.Length +
                signatureBytes.LongLength;
        }

        private static void AddRelatedSignatureCertificates(string filePath, params byte[][] certificates) {
            using WordprocessingDocument package = WordprocessingDocument.Open(filePath, true);
            XmlSignaturePart signaturePart = package.DigitalSignatureOriginPart!.XmlSignatureParts.Single();
            foreach (byte[] certificate in certificates) {
                ExtendedPart certificatePart = signaturePart.AddExtendedPart(
                    "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/certificate",
                    "application/vnd.openxmlformats-package.digital-signature-certificate",
                    "cer");
                using var stream = new MemoryStream(certificate);
                certificatePart.FeedData(stream);
            }
        }
    }
}
