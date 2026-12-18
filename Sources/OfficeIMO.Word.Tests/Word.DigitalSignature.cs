using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Word.OpenXml;
using System.Security.Cryptography;
using System.Security.Cryptography.Xml;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Security;
using OfficeIMO.Word;
using Xunit;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void Test_DigitalSignature_RequiredIndeterminateRevocationIsNotValidUnderPolicy() {
            var reference = new OfficePackageSignatureReferenceInfo(
                "/word/document.xml",
                "http://www.w3.org/2001/04/xmlenc#sha256",
                "T2ZmaWNlSU1P",
                "/word/document.xml",
                true,
                Array.Empty<string>(),
                OfficePackageSignatureValidationState.Passed,
                null);
            var signaturePart = new OfficePackageSignaturePartInfo(
                "/_xmlsignatures/sig1.xml",
                0,
                true,
                null,
                new[] { reference },
                Array.Empty<OfficePackageSignatureTimestampInfo>(),
                Array.Empty<string>(),
                Array.Empty<byte[]>(),
                null);
            OfficePackageSignaturePartValidationResult CreateResult(bool revocationRequired) => new(
                signaturePart,
                OfficePackageSignatureValidationState.Passed,
                OfficePackageSignatureValidationState.Passed,
                OfficePackageSignatureValidationState.NotChecked,
                OfficePackageSignatureValidationState.NotPresent,
                true,
                revocationRequired,
                null,
                Array.Empty<Rfc3161TimestampVerificationResult>(),
                Array.Empty<SecurityFinding>());

            Assert.False(CreateResult(revocationRequired: true).IsValidUnderPolicy);
            Assert.True(CreateResult(revocationRequired: false).IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_MissingPart_ReturnsNull() {
            string tempFile = Path.GetTempFileName();
            using (WordDocument document = WordDocument.Create(tempFile)) {
                Assert.False(document.ApplicationProperties.HasDigitalSignatureMetadata);
                WordSignatureInfo signatures = document.InspectSignatures();
                Assert.False(signatures.HasSignatures);
                Assert.Equal(0, signatures.FindingCount);
                document.Save();
            }

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(tempFile, SecurityProvider);
            Assert.False(validation.SignatureInfo.HasSignatures);
            Assert.Empty(validation.Signatures);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_PartDeleted_ReturnsNull() {
            string tempFile = Path.GetTempFileName();
            using (WordDocument document = WordDocument.Create(tempFile)) {
                document.ApplicationProperties.HasDigitalSignatureMetadata = true;
                Assert.True(document.ApplicationProperties.HasDigitalSignatureMetadata);
                WordPartView? extendedPart = WordPackageXml.ExtendedProperties(document);
                Assert.NotNull(extendedPart);
                WordPackageXml.DeletePart(document, extendedPart);
                Assert.False(document.ApplicationProperties.HasDigitalSignatureMetadata);
            }
        }

        [Fact]
        public void Test_DigitalSignature_InspectSignaturesReportsPackageMetadata() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMetadata.docx");
            byte[] signatureBytes = CreateSignatureXml();

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed metadata carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                WordSignatureInfo signatures = document.InspectSignatures();

                Assert.True(signatures.HasSignatures);
                Assert.True(signatures.HasDigitalSignatureOriginPart);
                Assert.True(signatures.HasApplicationSignatureMetadata);
                Assert.Contains("origin.sigs", signatures.OriginPartUri, System.StringComparison.OrdinalIgnoreCase);
                WordSignaturePartInfo signaturePart = Assert.Single(signatures.SignatureParts);
                Assert.Contains("_xmlsignatures", signaturePart.Uri, System.StringComparison.OrdinalIgnoreCase);
                Assert.Equal("http://www.w3.org/2001/04/xmldsig-more#rsa-sha256", signaturePart.SignatureMethodAlgorithm);
                Assert.Contains("http://www.w3.org/2001/04/xmlenc#sha256", signaturePart.DigestMethodAlgorithms);
                WordSignatureReferenceInfo signedReference = Assert.Single(signaturePart.SignedReferences);
                Assert.Equal(
                    "/word/document.xml?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml",
                    signedReference.Uri);
                Assert.Equal("http://www.w3.org/2001/04/xmlenc#sha256", signedReference.DigestMethodAlgorithm);
                Assert.True(signedReference.HasDigestValue);
                Assert.Equal("T2ZmaWNlSU1P", signedReference.DigestValue);
                Assert.True(signedReference.IsPackagePartReference);
                Assert.Equal("/word/document.xml", signedReference.TargetPartUri);
                Assert.True(signedReference.TargetPartExists);
                Assert.Contains("CN=OfficeIMO Test", signaturePart.X509SubjectNames);
                Assert.Empty(signatures.UnsupportedDetails);
            }

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);
            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.True(signature.SignaturePart.IsReachableFromOrigin);
            Assert.Equal(
                OfficePackageSignatureValidationState.Failed,
                Assert.Single(signature.SignaturePart.SignedReferences).DigestVerificationStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.NotPresent, signature.CertificateChainStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcSignerCertificateMissing");
            Assert.False(validation.IsCryptographicallyValid);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_InspectSignaturesReportsTimestampMetadataWithoutValidationClaim() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTimestampMetadata.docx");
            const string opcTimestampValue = "2026-06-30T08:15:30Z";
            const string xadesTimestampValue = "2026-06-30T08:16:30Z";

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Timestamp metadata carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(
                filePath,
                CreateSignatureXml(
                    includeOpcSignatureTime: true,
                    opcSignatureTimeValue: opcTimestampValue,
                    includeXadesSigningTime: true,
                    xadesSigningTimeValue: xadesTimestampValue));

            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                WordSignaturePartInfo signaturePart = Assert.Single(document.InspectSignatures().SignatureParts);

                Assert.Equal(2, signaturePart.Timestamps.Count);
                Assert.Contains(signaturePart.Timestamps, timestamp =>
                    timestamp.Kind == "SignatureTime" &&
                    timestamp.Value == opcTimestampValue &&
                    timestamp.Format == "YYYY-MM-DDThh:mm:ssTZD");
                Assert.Contains(signaturePart.Timestamps, timestamp =>
                    timestamp.Kind == "SigningTime" &&
                    timestamp.Value == xadesTimestampValue &&
                    timestamp.Format == null);
            }

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);
            Assert.NotEqual(OfficePackageSignatureValidationState.Passed, Assert.Single(validation.Signatures).TimestampStatus);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesSupportsSignedFixture() {
            string sourcePath = GetFixtureDoc(Path.Combine("Word", "PremiumGaps", "DigitalSignatures", "signed-valid.docx"));
            Assert.True(File.Exists(sourcePath), $"Missing signed DOCX fixture: {sourcePath}");

            using (WordDocument document = WordDocument.Load(sourcePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                WordSignatureInfo signatures = document.InspectSignatures();

                Assert.True(signatures.HasSignatures);
                Assert.True(signatures.HasDigitalSignatureOriginPart);
                Assert.NotEmpty(signatures.SignatureParts);
                Assert.Contains(signatures.SignatureParts.SelectMany(part => part.X509SubjectNames), subject =>
                    subject.Contains("OfficeIMO Fixture Package Signing", System.StringComparison.OrdinalIgnoreCase));
            }

            OfficePackageSignatureValidationOptions validationOptions = TrustingSignatureValidationOptions();
            validationOptions.CertificateValidation.DisableCertificateDownloads = false;
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(sourcePath, SecurityProvider, validationOptions);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.True(validation.IsCryptographicallyValid, DescribeFindings(validation));
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.CertificateChainStatus);
            Assert.Equal(OfficePackageSignatureValidationState.NotChecked, signature.RevocationStatus);
            Assert.Equal(OfficePackageSignatureValidationState.NotPresent, signature.TimestampStatus);
            Assert.False(validation.IsValidUnderPolicy);
            Assert.Contains(signature.Findings, finding => finding.Code == "CertificateEnhancedKeyUsageInvalid");
            Assert.Contains(signature.SignaturePart.Timestamps, timestamp => !string.IsNullOrWhiteSpace(timestamp.Value));
            Assert.Contains(signature.SignaturePart.SignedReferences, reference =>
                reference.DigestValue != null &&
                reference.IsPackagePartReference &&
                reference.TargetPartExists == true);
        }

        [Fact]
        public void Test_DigitalSignature_DefaultCertificatePolicyDisablesIssuerDownloadsAndAllowsOptIn() {
            string sourcePath = GetFixtureDoc(Path.Combine("Word", "PremiumGaps", "DigitalSignatures", "signed-valid.docx"));

            bool defaultChainEvaluated = false;
            bool? defaultDisableCertificateDownloads = null;
            var defaultOptions = new OfficePackageSignatureValidationOptions();
            defaultOptions.CertificateValidation.ChainEvaluator = (_, chain) => {
                defaultChainEvaluated = true;
                defaultDisableCertificateDownloads = ReadDisableCertificateDownloads(chain.ChainPolicy);
                return true;
            };
            OfficePackageSignatureValidationReport defaultValidation = WordDocument.ValidateSignatures(sourcePath, SecurityProvider, defaultOptions);

            bool optInChainEvaluated = false;
            bool? optedInDisableCertificateDownloads = null;
            var optInOptions = new OfficePackageSignatureValidationOptions();
            optInOptions.CertificateValidation.DisableCertificateDownloads = false;
            optInOptions.CertificateValidation.ChainEvaluator = (_, chain) => {
                optInChainEvaluated = true;
                optedInDisableCertificateDownloads = ReadDisableCertificateDownloads(chain.ChainPolicy);
                return true;
            };
            WordDocument.ValidateSignatures(sourcePath, SecurityProvider, optInOptions);

            if (typeof(X509ChainPolicy).GetProperty("DisableCertificateDownloads") != null) {
                Assert.True(defaultChainEvaluated);
                Assert.True(optInChainEvaluated);
                Assert.True(defaultDisableCertificateDownloads);
                Assert.False(optedInDisableCertificateDownloads);
            } else {
                Assert.False(defaultChainEvaluated);
                Assert.True(optInChainEvaluated);
                Assert.Contains(AllSignatureFindings(defaultValidation), finding =>
                    finding.Code == "CertificateDownloadPolicyUnavailable");
            }
        }

        [Fact]
        public void Test_DigitalSignature_DefaultOfflinePolicyBuildsCompleteEmbeddedChain() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureOfflineFallback.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Complete offline certificate path");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);

            bool chainEvaluated = false;
            var options = new OfficePackageSignatureValidationOptions();
            options.CertificateValidation.ChainEvaluator = (_, _) => {
                chainEvaluated = true;
                return true;
            };
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);
            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);

            if (typeof(X509ChainPolicy).GetProperty("DisableCertificateDownloads") != null) {
                Assert.True(chainEvaluated);
                Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CertificateChainStatus);
                Assert.DoesNotContain(signature.Findings, finding =>
                    finding.Code == "CertificateDownloadPolicyUnavailable");
            } else {
                Assert.False(chainEvaluated);
                Assert.NotEqual(OfficePackageSignatureValidationState.Passed, signature.CertificateChainStatus);
                Assert.Contains(signature.Findings, finding =>
                    finding.Code == "CertificateDownloadPolicyUnavailable");
            }
        }

        [Fact]
        public void Test_DigitalSignature_MetadataInspectionDefersTransformAwareDigestsToValidation() {
            string sourcePath = GetFixtureDoc(Path.Combine("Word", "PremiumGaps", "DigitalSignatures", "signed-valid.docx"));
            using (WordDocument document = WordDocument.Load(sourcePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                WordSignatureReferenceInfo[] inspectedTransformedReferences = document.InspectSignatures().SignatureParts
                    .SelectMany(part => part.SignedReferences)
                    .Where(reference => reference.TransformAlgorithms.Count > 0)
                    .ToArray();

                Assert.NotEmpty(inspectedTransformedReferences);
                Assert.All(inspectedTransformedReferences, reference =>
                    Assert.Equal(OfficePackageSignatureValidationState.NotChecked, reference.DigestVerificationStatus));
            }

            OfficePackageSignatureReferenceInfo[] validatedTransformedReferences =
                AllSignedReferences(WordDocument.ValidateSignatures(sourcePath, SecurityProvider))
                    .Where(reference => reference.TransformAlgorithms.Count > 0)
                    .ToArray();
            Assert.NotEmpty(validatedTransformedReferences);
            Assert.All(validatedTransformedReferences, reference =>
                Assert.Equal(OfficePackageSignatureValidationState.Passed, reference.DigestVerificationStatus));
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesVerifiesSimplePackagePartDigest() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureValidSimpleDigest.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Simple digest verification carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, CreateSignatureXml(digestValue: ComputePackagePartSha256Digest(filePath, "/word/document.xml")));

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignatureReferenceInfo signedReference = Assert.Single(AllSignedReferences(validation));
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signedReference.DigestVerificationStatus);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesReportsMismatchedSimplePackagePartDigest() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMismatchedSimpleDigest.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Mismatched digest verification carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, CreateSignatureXml(digestValue: "T2ZmaWNlSU1P"));

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignatureReferenceInfo signedReference = Assert.Single(AllSignedReferences(validation));
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signedReference.DigestVerificationStatus);
            Assert.False(validation.IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_DigestValidationRejectsSignedContentTypeMismatch() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureContentTypeBinding.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Content type binding");
                document.Save();
            }

            XNamespace ds = "http://www.w3.org/2000/09/xmldsig#";
            using var archive = new OfficePackageSignatureArchive(File.ReadAllBytes(filePath));
            var reference = new XElement(ds + "Reference",
                new XAttribute("URI", "/word/document.xml?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml"),
                new XElement(ds + "DigestMethod", new XAttribute("Algorithm", "http://www.w3.org/2001/04/xmlenc#sha256")));
            reference.Add(new XElement(ds + "DigestValue", archive.ComputeDigestValue(reference, 16 * 1024 * 1024)));
            reference.SetAttributeValue("URI", "/word/document.xml?ContentType=application%2Foctet-stream");

            OfficePackageDigestResult result = archive.VerifyReference(reference, 16 * 1024 * 1024);

            Assert.Equal(OfficeIMO.Security.OfficePackageSignatureValidationState.Failed, result.Status);
            Assert.Contains("content type", result.Detail, System.StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void Test_DigitalSignature_FragmentBearingPackageReferenceIsUnsupported() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureFragmentReference.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Fragment-bearing package reference");
                document.Save();
            }
            string digest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            AddDigitalSignatureMetadata(filePath, CreateSignatureXml(
                referenceUri: "/word/document.xml#target",
                digestValue: digest));

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            Assert.DoesNotContain(AllSignedReferences(validation), reference =>
                reference.DigestVerificationStatus == OfficePackageSignatureValidationState.Passed);
            Assert.False(validation.IsCryptographicallyValid);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_UnsupportedManifestReferenceCannotPassCoveragePolicy() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnsupportedManifestReference.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unsupported manifest reference");
                document.Save();
            }
            string documentDigest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"#manifest\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference></SignedInfo>" +
                "<Object><Manifest Id=\"manifest\">" +
                "<Reference URI=\"/word/document.xml\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>" + documentDigest + "</DigestValue></Reference>" +
                "<Reference URI=\"https://example.invalid/external\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference>" +
                "</Manifest></Object></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            Assert.Contains(AllSignedReferences(validation), reference => !reference.IsPackagePartReference);
            Assert.False(validation.IsCryptographicallyValid);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_IgnoresPackageReferencesInUnsignedManifestObjects() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnsignedManifest.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unsigned manifest must not establish package coverage");
                document.Save();
            }
            string documentDigest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"#signed-object\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference></SignedInfo>" +
                "<Object Id=\"signed-object\"><SignatureProperties /></Object>" +
                "<Object><Manifest><Reference URI=\"/word/document.xml\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>" + documentDigest + "</DigestValue></Reference></Manifest></Object>" +
                "</Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignaturePartInfo part = Assert.Single(validation.SignatureInfo.SignatureParts);
            Assert.DoesNotContain(part.SignedReferences, reference => reference.IsPackagePartReference);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_EmptyUriReferenceDoesNotAuthenticateExcludedManifest() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureEmptyUriManifest.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Empty URI excludes the signature subtree");
                document.Save();
            }
            string documentDigest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"\"><Transforms><Transform Algorithm=\"http://www.w3.org/2000/09/xmldsig#enveloped-signature\" /></Transforms>" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference></SignedInfo>" +
                "<Object><Manifest><Reference URI=\"/word/document.xml\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>" + documentDigest + "</DigestValue></Reference></Manifest></Object>" +
                "</Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignaturePartInfo part = Assert.Single(validation.SignatureInfo.SignatureParts);
            Assert.DoesNotContain(part.SignedReferences, reference => reference.IsPackagePartReference);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_FragmentTransformCannotAuthenticateExcludedNestedManifest() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTransformedFragmentManifest.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Fragment transforms must preserve authenticated manifests");
                document.Save();
            }
            string documentDigest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"#signed-object\"><Transforms><Transform Algorithm=\"http://www.w3.org/TR/1999/REC-xpath-19991116\">" +
                "<XPath>not(ancestor-or-self::Manifest)</XPath></Transform></Transforms>" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference></SignedInfo>" +
                "<Object Id=\"signed-object\"><Manifest><Reference URI=\"/word/document.xml\">" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>" + documentDigest + "</DigestValue>" +
                "</Reference></Manifest><SignatureProperties /></Object></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignaturePartInfo part = Assert.Single(validation.SignatureInfo.SignatureParts);
            Assert.DoesNotContain(part.SignedReferences, reference => reference.IsPackagePartReference);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_ChargesEveryDuplicateReferenceReadToTheDigestBudget() {
            string documentContentType = "application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml";
            string CreatePackage(string name, int referenceCount, out string reference) {
                string path = Path.Combine(_directoryWithFiles, name);
                using (WordDocument document = WordDocument.Create(path)) {
                    document.AddParagraph(new string('x', 4096));
                    document.Save();
                }
                reference = "<Reference URI=\"/word/document.xml?ContentType=" + documentContentType + "\">" +
                    "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>" +
                    ComputePackagePartSha256Digest(path, "/word/document.xml") + "</DigestValue></Reference>";
                var references = new StringBuilder();
                for (int i = 0; i < referenceCount; i++) references.Append(reference);
                AddDigitalSignatureMetadata(path, Encoding.UTF8.GetBytes(
                    "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo>" +
                    "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                    references + "</SignedInfo></Signature>"));
                return path;
            }
            string single = CreatePackage("WordDigitalSignatureDigestWorkSingle.docx", 1, out _);
            string duplicate = CreatePackage("WordDigitalSignatureDigestWorkDuplicate.docx", 2, out string referenceXml);
            long documentPartBytes;
            using (ZipArchive archive = ZipFile.OpenRead(duplicate)) {
                documentPartBytes = archive.GetEntry("word/document.xml")!.Length;
            }

            OfficePackageSignatureValidationReport singleControl = WordDocument.ValidateSignatures(single, SecurityProvider);
            OfficePackageSignatureValidationReport duplicateControl = WordDocument.ValidateSignatures(duplicate, SecurityProvider);

            OfficePackageSignaturePartInfo controlPart = Assert.Single(duplicateControl.SignatureInfo.SignatureParts);
            Assert.False(controlPart.HasParseError, controlPart.ParseError);
            Assert.Equal(2, controlPart.SignedReferences.Count);
            Assert.All(controlPart.SignedReferences, reference =>
                Assert.Equal(OfficePackageSignatureValidationState.Passed, reference.DigestVerificationStatus));
            // The second reference adds its own XML and a second full read of the part.
            Assert.Equal(Encoding.UTF8.GetByteCount(referenceXml) + documentPartBytes,
                duplicateControl.SignatureInfo.InspectionBytes - singleControl.SignatureInfo.InspectionBytes);

            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxTotalDigestBytes = duplicateControl.SignatureInfo.InspectionBytes - 1;
            OfficePackageSignatureValidationReport limited = WordDocument.ValidateSignatures(duplicate, SecurityProvider, options);

            OfficePackageSignaturePartInfo limitedPart = Assert.Single(limited.SignatureInfo.SignatureParts);
            Assert.True(limitedPart.HasParseError);
            Assert.Contains("aggregate", limitedPart.ParseError, StringComparison.OrdinalIgnoreCase);
            Assert.False(limited.IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_ChargesEveryPackageTransformPassToDigestWorkBudget() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTransformDigestWorkBudget.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph(new string('x', 4096));
                document.Save();
            }
            long documentPartLength;
            using (ZipArchive archive = ZipFile.OpenRead(filePath)) {
                documentPartLength = archive.GetEntry("word/document.xml")!.Length;
            }
            string transforms =
                "<Transforms>" +
                "<Transform Algorithm=\"" + SignedXml.XmlDsigC14NTransformUrl + "\" />" +
                "<Transform Algorithm=\"" + SignedXml.XmlDsigC14NTransformUrl + "\" />" +
                "</Transforms>";
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo>" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"/word/document.xml?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml\">" + transforms +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference>" +
                "</SignedInfo></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxTotalDigestBytes = checked(documentPartLength * 2);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            OfficePackageSignaturePartInfo part = Assert.Single(validation.SignatureInfo.SignatureParts);
            Assert.True(part.HasParseError);
            Assert.Empty(part.SignedReferences);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_CountsAllSignedInfoReferencesBeforeCryptographicValidation() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSignedInfoReferenceLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("SignedInfo reference count resource limit");
                document.Save();
            }
            string documentDigest = ComputePackagePartSha256Digest(filePath, "/word/document.xml");
            string digest = "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue>";
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo>" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"/word/document.xml\"><DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>" + documentDigest + "</DigestValue></Reference>" +
                "<Reference URI=\"#payload\">" + digest + "</Reference>" +
                "</SignedInfo><Object Id=\"payload\">payload</Object></Signature>");
            AddDigitalSignatureMetadata(filePath, signatureBytes);
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxSignedReferences = 1;

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.True(signature.SignaturePart.HasParseError);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcSignatureMalformed");
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_ArchiveDoesNotTreatZipDirectoryEntriesAsPackageParts() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureDirectoryEntry.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Explicit ZIP directory entry");
                document.Save();
            }
            using (ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update)) {
                archive.CreateEntry("custom/");
            }

            using var package = new OfficePackageSignatureArchive(File.ReadAllBytes(filePath));

            Assert.False(package.ContainsPart("/custom/"));
            Assert.DoesNotContain(package.PartUris, uri => uri.EndsWith("/", System.StringComparison.Ordinal));
            Assert.DoesNotContain("/custom/", package.PartUris);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesLeavesTransformedDigestVerificationUnsupported() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTransformedDigestUnsupported.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Transformed digest verification carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(
                filePath,
                CreateSignatureXml(
                    digestValue: ComputePackagePartSha256Digest(filePath, "/word/document.xml"),
                    transformAlgorithm: "http://www.w3.org/2000/09/xmldsig#enveloped-signature"));

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignatureReferenceInfo signedReference = Assert.Single(AllSignedReferences(validation));
            Assert.Equal(OfficePackageSignatureValidationState.Unsupported, signedReference.DigestVerificationStatus);
            Assert.Equal("http://www.w3.org/2000/09/xmldsig#enveloped-signature", Assert.Single(signedReference.TransformAlgorithms));
            Assert.False(validation.IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesReportsMissingReferenceDigestValue() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMissingDigestValue.docx");
            byte[] signatureBytes = CreateSignatureXml(includeDigestValue: false);

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Missing reference digest value carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignatureReferenceInfo signedReference = Assert.Single(AllSignedReferences(validation));
            Assert.Null(signedReference.DigestValue);
            Assert.NotEqual(OfficePackageSignatureValidationState.Passed, signedReference.DigestVerificationStatus);
            Assert.False(validation.IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesReportsMissingSignedPackagePartReference() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMissingSignedPart.docx");
            byte[] signatureBytes = CreateSignatureXml("/word/missing.xml");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Missing signed package part carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignatureReferenceInfo signedReference = Assert.Single(AllSignedReferences(validation));
            Assert.True(signedReference.IsPackagePartReference);
            Assert.Equal("/word/missing.xml", signedReference.TargetPartUri);
            Assert.False(signedReference.TargetPartExists);
            Assert.False(validation.IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesReportsMalformedXmlSignaturePart() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMalformed.docx");
            byte[] signatureBytes = Encoding.UTF8.GetBytes("<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\"><SignedInfo>");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Malformed signature metadata carrier");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.True(signature.SignaturePart.HasParseError);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.CryptographicStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcSignatureMalformed");
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesReportsOversizedSignatureWithoutThrowing() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureOversized.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Oversized signature resource limit");
                document.Save();
            }
            AddDigitalSignatureMetadata(filePath, Encoding.UTF8.GetBytes("<Signature>" + new string('x', 2048) + "</Signature>"));
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxSignatureBytes = 256;

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            Assert.True(Assert.Single(validation.SignatureInfo.SignatureParts).HasParseError);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationRejectsSignatureCountBeforeParsingParts() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCount.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signature count resource limit");
                document.Save();
            }
            AddDigitalSignatureMetadata(filePath, Encoding.UTF8.GetBytes("not xml"), signatureCount: 2);
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxSignatureParts = 1;

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            Assert.False(validation.SignatureInfo.SignatureDiscoveryComplete);
            Assert.True(validation.SignatureInfo.SignatureParts.Count <= 1);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_ArchivePartLimitStopsInspectionBeforePackageTraversal() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureArchivePartLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Bounded archive failure must stop digest work");
                document.Save();
            }
            AddDigitalSignatureMetadata(filePath, CreateSignatureXml(
                digestValue: ComputePackagePartSha256Digest(filePath, "/word/document.xml")));
            var bounded = new OfficePackageSignatureValidationOptions();
            bounded.Inspection.MaxPackageParts = 1;

            Assert.Throws<OfficePackageSignatureResourceLimitException>(() =>
                WordDocument.ValidateSignatures(filePath, SecurityProvider, bounded));

            Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider).SignatureInfo.SignatureParts);
        }

        [Fact]
        public void Test_DigitalSignature_SigningRejectsReferenceCountOutsideConfiguredLimitAtomically() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureReferenceLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signing reference limit");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions { MaxSignedReferences = 1 });

            Assert.False(result.Succeeded);
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_SigningChargesRelationshipReferencesAgainstConfiguredLimit() {
            string sourcePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureRelationshipReferenceSource.docx");
            using (WordDocument document = WordDocument.Create(sourcePath)) {
                document.AddParagraph("Relationship reference budget");
                document.Save();
            }
            string probePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureRelationshipReferenceProbe.docx");
            string boundaryPath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureRelationshipReferenceBoundary.docx");
            string exactPath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureRelationshipReferenceExact.docx");
            File.Copy(sourcePath, probePath);
            File.Copy(sourcePath, boundaryPath);
            File.Copy(sourcePath, exactPath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            var probeOptions = new OfficePackageSigningOptions {
                PartUris = new[] { "/word/document.xml" },
                IncludePackageRelationships = true,
                IncludePartRelationships = false
            };
            OfficePackageSigningResult probe = WordDocument.SignPackage(probePath, SecurityProvider, certificate, probeOptions);
            Assert.True(probe.Succeeded, string.Join(Environment.NewLine, probe.Details));
            Assert.True(probe.SignedRelationshipSelectorCount > 0);
            int limitWithoutRelationshipReference = checked(
                probe.SignedPartCount + probe.SignedRelationshipSelectorCount + 1);

            OfficePackageSigningResult boundary = WordDocument.SignPackage(boundaryPath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions {
                    PartUris = probeOptions.PartUris,
                    IncludePackageRelationships = true,
                    IncludePartRelationships = false,
                    MaxSignedReferences = limitWithoutRelationshipReference
                });
            OfficePackageSigningResult exact = WordDocument.SignPackage(exactPath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions {
                    PartUris = probeOptions.PartUris,
                    IncludePackageRelationships = true,
                    IncludePartRelationships = false,
                    MaxSignedReferences = checked(limitWithoutRelationshipReference + 1)
                });

            Assert.False(boundary.Succeeded);
            Assert.True(exact.Succeeded, string.Join(Environment.NewLine, exact.Details));
        }

        [Theory]
        [InlineData("idPackageObject")]
        [InlineData("idSignatureTime")]
        public void Test_DigitalSignature_SigningRejectsReservedInternalSignatureIdsAtomically(string signatureId) {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureReservedId.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Reserved signature identifiers");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions { SignatureId = signatureId });

            Assert.False(result.Succeeded);
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
            using WordprocessingDocument preserved = WordprocessingDocument.Open(filePath, false);
            Assert.Null(preserved.DigitalSignatureOriginPart);
        }

        [Fact]
        public void Test_DigitalSignature_SigningRejectsCertificateCountOutsideConfiguredLimitAtomically() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSigningCertificateLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signing certificate limit");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            using X509Certificate2 additional = CreateSelfSignedSigningCertificate("CN=OfficeIMO Additional Certificate");
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                signer,
                new OfficePackageSigningOptions {
                    AdditionalCertificates = new[] { additional },
                    MaxCertificates = 1
                });

            Assert.False(result.Succeeded);
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_SigningRejectsFinalPackageOutsideConfiguredByteLimitAtomically() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureFinalPackageByteLimit.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Final signed-package byte limit");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions { MaxPackageBytes = originalBytes.LongLength });

            Assert.False(result.Succeeded);
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_ValidationCountsDeclaredEmbeddedCertificates() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCertificateCount.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Certificate count resource limit");
                document.Save();
            }
            using X509Certificate2 first = CreateSelfSignedSigningCertificate("CN=OfficeIMO Certificate One");
            using X509Certificate2 second = CreateSelfSignedSigningCertificate("CN=OfficeIMO Certificate Two");
            AddDigitalSignatureMetadata(filePath, CreateSignatureXmlWithCertificates(
                System.Convert.ToBase64String(first.Export(X509ContentType.Cert)),
                System.Convert.ToBase64String(second.Export(X509ContentType.Cert))));
            var bounded = new OfficePackageSignatureValidationOptions();
            bounded.Inspection.MaxCertificates = 1;
            var allowed = new OfficePackageSignatureValidationOptions();
            allowed.Inspection.MaxCertificates = 2;

            Assert.True(Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider, bounded).SignatureInfo.SignatureParts).HasParseError);
            Assert.False(Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider, allowed).SignatureInfo.SignatureParts).HasParseError);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationBoundsEmbeddedCertificateBeforeDecoding() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCertificateBytes.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Certificate byte resource limit");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            byte[] certificateBytes = certificate.Export(X509ContentType.Cert);
            AddDigitalSignatureMetadata(filePath, CreateSignatureXmlWithCertificates(System.Convert.ToBase64String(certificateBytes)));
            var bounded = new OfficePackageSignatureValidationOptions();
            bounded.Inspection.MaxCertificateBytes = certificateBytes.LongLength - 1;
            var allowed = new OfficePackageSignatureValidationOptions();
            allowed.Inspection.MaxCertificateBytes = certificateBytes.LongLength;

            Assert.True(Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider, bounded).SignatureInfo.SignatureParts).HasParseError);
            Assert.False(Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider, allowed).SignatureInfo.SignatureParts).HasParseError);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationBoundsAggregateCertificateBytesPerSignature() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureAggregateCertificateBytes.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Aggregate certificate byte resource limit");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            byte[] certificateBytes = certificate.Export(X509ContentType.Cert);
            string encoded = System.Convert.ToBase64String(certificateBytes);
            AddDigitalSignatureMetadata(filePath, CreateSignatureXmlWithCertificates(encoded, encoded));
            var bounded = new OfficePackageSignatureValidationOptions();
            bounded.Inspection.MaxTotalCertificateBytes = certificateBytes.LongLength + 1;
            var allowed = new OfficePackageSignatureValidationOptions();
            allowed.Inspection.MaxTotalCertificateBytes = certificateBytes.LongLength * 2;

            Assert.True(Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider, bounded).SignatureInfo.SignatureParts).HasParseError);
            Assert.False(Assert.Single(WordDocument.ValidateSignatures(filePath, SecurityProvider, allowed).SignatureInfo.SignatureParts).HasParseError);
        }

        [Fact]
        public void Test_DigitalSignature_ValidationIgnoresCertificateNamedBusinessDataOutsideKeyInfo() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCertificateBusinessData.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Certificate-like business data");
                document.Save();
            }
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            string signatureXml = Encoding.UTF8.GetString(CreateSignatureXmlWithCertificates(
                System.Convert.ToBase64String(certificate.Export(X509ContentType.Cert))));
            signatureXml = signatureXml.Replace(
                "<SignatureValue>",
                "<Object><X509Certificate>!</X509Certificate><X509Certificate>!</X509Certificate></Object><SignatureValue>");
            AddDigitalSignatureMetadata(filePath, Encoding.UTF8.GetBytes(signatureXml));
            var options = new OfficePackageSignatureValidationOptions();
            options.Inspection.MaxCertificates = 1;

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            Assert.Null(Assert.Single(validation.SignatureInfo.SignatureParts).ParseError);
            Assert.False(Assert.Single(validation.SignatureInfo.SignatureParts).HasParseError);
        }

        [Fact]
        public void Test_DigitalSignature_ValidateSignaturesReportsApplicationMetadataWithoutOriginAsUnsupported() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureApplicationOnly.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Application signature metadata only");
                document.ApplicationProperties.HasDigitalSignatureMetadata = true;
                document.Save(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup });
            }

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            Assert.True(validation.SignatureInfo.HasSignatures);
            Assert.True(validation.SignatureInfo.HasApplicationSignatureMetadata);
            Assert.False(validation.SignatureInfo.HasDigitalSignatureOriginPart);
            Assert.Empty(validation.Signatures);
            Assert.False(validation.IsCryptographicallyValid);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_NoOpSavePreservesSignatureMetadataParts() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignaturePreserve.docx");
            byte[] signatureBytes = CreateSignatureXml();

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed no-op save");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.Save(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup });
            }

            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                Assert.NotNull(package.DigitalSignatureOriginPart);
                XmlSignaturePart signaturePart = Assert.Single(package.DigitalSignatureOriginPart!.XmlSignatureParts);
                using Stream stream = signaturePart.GetStream(FileMode.Open, FileAccess.Read);
                using var buffer = new MemoryStream();
                stream.CopyTo(buffer);
                Assert.Equal(signatureBytes, buffer.ToArray());
                Assert.NotNull(package.ExtendedFilePropertiesPart?.Properties?.DigitalSignature);
            }

            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                WordFeatureFinding signatures = Assert.Single(document.InspectFeatures().FindFeatures("Digital signatures"));

                Assert.Equal(OfficeFeatureSupportLevel.PartiallyEditable, signatures.SupportLevel);
                Assert.Contains(signatures.Details, detail => detail.Contains("origin.sigs", System.StringComparison.OrdinalIgnoreCase));
                Assert.Contains(signatures.Details, detail => detail.Contains("_xmlsignatures", System.StringComparison.OrdinalIgnoreCase));
                Assert.Contains("validated", signatures.Note, System.StringComparison.OrdinalIgnoreCase);
                Assert.Contains("VBA macro-project signatures", signatures.Note, System.StringComparison.OrdinalIgnoreCase);
            }
        }

        [Fact]
        public void Test_DigitalSignature_SaveBlocksSignedDocumentByDefault() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSaveBlocked.docx");
            byte[] signatureBytes = CreateSignatureXml();

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed blocked save");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.AddParagraph("Mutation after signing");

                WordSignatureSavePolicyException exception = Assert.Throws<WordSignatureSavePolicyException>(() => document.Save());

                Assert.Equal("Save", exception.Operation);
                Assert.True(exception.SignatureInfo.HasSignatures);
                Assert.Contains("may invalidate existing signatures", exception.Message, System.StringComparison.OrdinalIgnoreCase);
                Assert.Contains("SignatureMutationPolicy", exception.Message, System.StringComparison.Ordinal);
            }
        }

        [Fact]
        public void Test_DigitalSignature_SaveAllowsExplicitInvalidationPolicy() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSaveAllowed.docx");
            byte[] signatureBytes = CreateSignatureXml();

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed allowed save");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.AddParagraph("Mutation after signing");
                document.Save(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup });
            }

            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Mutation after signing");
                Assert.True(document.InspectSignatures().HasSignatures);
            }
        }

        [Theory]
        [InlineData(WordFileFormat.FlatOpc)]
        [InlineData(WordFileFormat.WordMl2003)]
        public void SaveOptions_RejectFormatsASaveCannotWrite(WordFileFormat format) =>
            Assert.Throws<ArgumentOutOfRangeException>(() => new WordSaveOptions { Format = format }.Validate());

        [Fact]
        public void SaveToAReadOnlyFile_KeepsSignaturesInTheOpenDocument() {
            string source = Path.Combine(_directoryWithFiles, Guid.NewGuid() + ".docx");
            string target = Path.Combine(_directoryWithFiles, Guid.NewGuid() + ".docx");
            using (WordDocument document = WordDocument.Create(source)) {
                document.AddParagraph("Signed");
                document.Save();
            }
            AddDigitalSignatureMetadata(source, CreateSignatureXml());
            File.WriteAllText(target, "Another file");
            File.SetAttributes(target, FileAttributes.ReadOnly);
            try {
                using WordDocument document = WordDocument.Load(source);
                document.AddParagraph("Edited");
                Assert.Throws<IOException>(() => document.SaveCopy(target, new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures }));
                Assert.True(document.InspectSignatures().HasSignatures);
            } finally {
                File.SetAttributes(target, FileAttributes.Normal);
            }
        }

        [Fact]
        public void Test_DigitalSignature_SaveRemovesInvalidatedSignatures() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSaveRemoved.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed removed save");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, CreateSignatureXml());

            using (WordDocument document = WordDocument.Load(filePath)) {
                document.AddParagraph("Mutation after signing");
                document.Save(new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures });
                document.AddParagraph("Second save");
                document.Save();
            }

            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                Assert.Null(package.DigitalSignatureOriginPart);
                Assert.Null(package.ExtendedFilePropertiesPart?.Properties?.DigitalSignature);
            }

            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Contains(document.Paragraphs, paragraph => paragraph.Text == "Second save");
                Assert.False(document.InspectSignatures().HasSignatures);
            }
        }

        [Fact]
        public void Test_DigitalSignature_OwnedDocumentPreservesOrRemovesSignatureMarkupAcrossSaves() {
            string path = Path.Combine(_directoryWithFiles, "WordDigitalSignatureOwnedFixture.docx");
            File.Copy(Path.Combine(AppContext.BaseDirectory, "Documents", "DocumentWithFootNotes.docx"), path, overwrite: true);
            AddDigitalSignatureMetadata(path, CreateSignatureXml(), signatureCount: 2);
            using (WordprocessingDocument signed = WordprocessingDocument.Open(path, true)) {
                var application = signed.ExtendedFilePropertiesPart!.Properties!;
                application.InsertBefore(new DocumentFormat.OpenXml.OpenXmlMiscNode(XmlNodeType.Comment,
                    "<!--Keep unrelated application metadata.-->"), application.DigitalSignature);
                application.Save();
            }

            using WordDocument document = WordDocument.Load(path);
            var held = document.AddParagraph("Pending edit of a signed fixture");
            document.AddSection();
            WordSignatureSavePolicyException blocked = Assert.Throws<WordSignatureSavePolicyException>(() => document.ToBytes());
            Assert.True(blocked.SignatureInfo.HasDigitalSignatureOriginPart);
            Assert.Equal("Pending edit of a signed fixture", held.Text);

            using var preserved = new MemoryStream(document.ToBytes(new WordSaveOptions {
                SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
            }));
            using (WordDocument reopened = WordDocument.Load(preserved)) {
                Assert.True(reopened.InspectSignatures().HasDigitalSignatureOriginPart);
                Assert.Equal(2, reopened.InspectSignatures().SignatureParts.Count);
                Assert.Contains(reopened.Paragraphs, paragraph => paragraph.Text == held.Text);
            }

            held.Text = "Retained after removing signatures";
            using var unsigned = new MemoryStream(document.ToBytes(new WordSaveOptions {
                SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
            }));
            Assert.False(document.InspectSignatures().HasSignatures);
            using WordDocument reopenedUnsigned = WordDocument.Load(unsigned);
            Assert.False(reopenedUnsigned.InspectSignatures().HasSignatures);
            Assert.Contains(reopenedUnsigned.Paragraphs, paragraph => paragraph.Text == held.Text);
            Assert.NotEmpty(reopenedUnsigned.Footnotes);
            using var unsignedPackage = new ZipArchive(unsigned, ZipArchiveMode.Read, leaveOpen: true);
            using var properties = new StreamReader(unsignedPackage.GetEntry("docProps/app.xml")!.Open());
            Assert.Contains("<!--Keep unrelated application metadata.-->", properties.ReadToEnd());
        }

        [Fact]
        public void Test_DigitalSignature_OwnedAdmissionRejectsMismatchedSignatureContentType() {
            string path = Path.Combine(_directoryWithFiles, "WordDigitalSignatureWrongContentType.docx");
            File.Copy(Path.Combine(AppContext.BaseDirectory, "Documents", "DocumentWithFootNotes.docx"), path, overwrite: true);
            AddDigitalSignatureMetadata(path, CreateSignatureXml());
            using var invalid = new MemoryStream();
            using (var source = ZipFile.OpenRead(path))
            using (var destination = new ZipArchive(invalid, ZipArchiveMode.Create, leaveOpen: true)) {
                foreach (ZipArchiveEntry entry in source.Entries) {
                    using Stream input = entry.Open();
                    using Stream output = destination.CreateEntry(entry.FullName).Open();
                    if (entry.FullName == "[Content_Types].xml") {
                        XDocument catalog = XDocument.Load(input);
                        catalog.Root!.Elements().Single(element =>
                                (string?)element.Attribute("ContentType") == OfficeOpcContentTypes.DigitalSignatureXmlSignature)
                            .SetAttributeValue("ContentType", "application/xml");
                        catalog.Save(output);
                    } else {
                        input.CopyTo(output);
                    }
                }
            }

            Assert.ThrowsAny<Exception>(() => WordDocument.Load(new MemoryStream(invalid.ToArray())));
        }

        [Fact]
        public void Test_DigitalSignature_ToDocxStreamBlocksSignedDocumentByDefault() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureStreamBlocked.docx");
            byte[] signatureBytes = CreateSignatureXml();

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed stream blocked");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Throws<WordSignatureSavePolicyException>(() => new System.IO.MemoryStream(document.ToBytes()));
                using MemoryStream stream = new System.IO.MemoryStream(document.ToBytes(options:
                    new WordSaveOptions { SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup }));

                Assert.True(stream.Length > 0);
            }
        }

        [Fact]
        public void Test_DigitalSignature_DisposeSignedAutoSavePropagatesPolicyFailureWithoutSaving() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureAutoSaveDispose.docx");
            byte[] signatureBytes = CreateSignatureXml();

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed autosave source");
                document.Save();
            }

            AddDigitalSignatureMetadata(filePath, signatureBytes);

            WordDocument loaded = WordDocument.Load(filePath, new WordLoadOptions {
                PersistenceMode = OfficeIMO.OfficeDocumentPersistenceMode.SaveOnDispose
            });
            loaded.AddParagraph("Mutation that should not autosave");
            Assert.Throws<WordSignatureSavePolicyException>(() => loaded.Dispose());

            Assert.False(filePath.IsFileLocked());
            using (WordDocument document = WordDocument.Load(filePath, new WordLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.DoesNotContain(document.Paragraphs, paragraph => paragraph.Text == "Mutation that should not autosave");
                Assert.True(document.InspectSignatures().HasSignatures);
            }
        }

        [Fact]
        public void Test_DigitalSignature_SignPackageCreatesCryptographicallyValidSignatureCrossPlatform() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSignedByAdapter.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Package signing adapter proof");
                document.Save();
            }
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                package.ExtendedFilePropertiesPart?.Properties?.DigitalSignature?.Remove();
                package.ExtendedFilePropertiesPart?.Properties?.Save();
            }

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions { SignatureId = "OfficeIMOTestSignature" });

            Assert.True(result.IsSupported);
            Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Details));
            Assert.True(result.SignedPartCount > 0);
            Assert.True(result.SignedRelationshipSelectorCount > 0);
            Assert.True(result.SignatureCount > 0);
            Assert.Matches("^/_xmlsignatures/sig[0-9]*\\.xml$", result.SignaturePartUri!);

            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                Assert.NotNull(package.DigitalSignatureOriginPart);
                Assert.NotEmpty(package.DigitalSignatureOriginPart!.XmlSignatureParts);
            }

            OfficePackageSignatureValidationOptions validationOptions = TrustingSignatureValidationOptions();
            validationOptions.CertificateValidation.DisableCertificateDownloads = false;
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, validationOptions);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.True(signature.SignaturePart.IsReachableFromOrigin);
            Assert.All(signature.SignaturePart.SignedReferences, reference =>
                Assert.Equal(OfficePackageSignatureValidationState.Passed, reference.DigestVerificationStatus));
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CertificateChainStatus);
            Assert.Equal(OfficePackageSignatureValidationState.NotPresent, signature.TimestampStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcClaimedSigningTimeNotTrusted");
            Assert.True(validation.IsValidUnderPolicy, DescribeFindings(validation));
        }

        [Fact]
        public void Test_DigitalSignature_SignPackagePreservesAConcurrentSourceChange() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureConcurrentSource.docx");
            string replacementPath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureConcurrentReplacement.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Original package state");
                document.Save();
            }
            using (WordDocument replacement = WordDocument.Create(replacementPath)) {
                replacement.AddParagraph("Concurrent package state");
                replacement.Save();
            }
            byte[] concurrentBytes = File.ReadAllBytes(replacementPath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            var options = new OfficePackageSigningOptions {
                BeforeCommit = (_, target) => File.WriteAllBytes(target, concurrentBytes)
            };

            OfficePackageSigningResult result = OfficePackageSignatureWriter.Sign(
                filePath,
                certificate,
                SecurityProvider,
                options);

            Assert.False(result.Succeeded);
            Assert.Contains(result.Details, detail =>
                detail.Contains("changed while its signature was being created", StringComparison.Ordinal));
            Assert.Equal(concurrentBytes, File.ReadAllBytes(filePath));
            using WordprocessingDocument preserved = WordprocessingDocument.Open(filePath, false);
            Assert.Null(preserved.DigitalSignatureOriginPart);
        }

        [Fact]
        public void Test_DigitalSignature_EditSavedWithPreservedMarkupFailsDigestValidation() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureEditedAfterSigning.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed source state");
                document.Save();
            }

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);
            OfficePackageSignatureValidationOptions options = TrustingSignatureValidationOptions();
            Assert.True(WordDocument.ValidateSignatures(filePath, SecurityProvider, options).IsValidUnderPolicy);

            using WordDocument loaded = WordDocument.Load(filePath);
            loaded.AddParagraph("Edit after signing");
            using var saved = new MemoryStream(loaded.ToBytes(new WordSaveOptions {
                SignatureMutationPolicy = OfficeSignatureMutationPolicy.PreserveSignatureMarkup
            }));
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(saved, SecurityProvider, options);

            Assert.Contains(AllSignedReferences(validation), reference =>
                reference.DigestVerificationStatus == OfficePackageSignatureValidationState.Failed);
            Assert.False(validation.IsCryptographicallyValid);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_RejectsTamperedSignedPackageObject() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTamperedSignedObject.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed-object digest validation");
                document.Save();
            }

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);
            TamperSignedPackageObject(filePath);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.CryptographicStatus);
            Assert.All(signature.SignaturePart.SignedReferences, reference =>
                Assert.Equal(OfficePackageSignatureValidationState.Passed, reference.DigestVerificationStatus));
            Assert.False(validation.IsValidUnderPolicy);
            Assert.Contains(signature.Findings, finding => finding.Code == "XmlSignatureInvalid");
        }

        [Fact]
        public void Test_DigitalSignature_RejectsUnsupportedSignedInfoTransformBeforeCryptographicValidation() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnsupportedSignedInfoTransform.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unsupported SignedInfo transform");
                document.Save();
            }

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);
            AddUnsupportedSignedInfoTransform(filePath);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.NotEqual(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcSignatureMalformed");
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_RejectsUnsupportedSignedInfoCanonicalizationBeforeCryptographicValidation() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnsupportedSignedInfoCanonicalization.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unsupported SignedInfo canonicalization");
                document.Save();
            }

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, certificate).Succeeded);
            SetSignedInfoCanonicalizationMethod(filePath, SignedXml.XmlDsigXsltTransformUrl);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Unsupported, signature.CryptographicStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "unsupported-signed-info-canonicalization-method");
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_CountersigningPreservesExistingSignedApplicationProperties() {
            string sourcePath = GetFixtureDoc(Path.Combine("Word", "PremiumGaps", "DigitalSignatures", "signed-valid.docx"));
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCountersignPreservesApplicationProperties.docx");
            File.Copy(sourcePath, filePath, overwrite: true);

            string existingSignatureUri;
            using (WordDocument original = WordDocument.Load(filePath, new WordLoadOptions {
                AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly
            })) {
                existingSignatureUri = Assert.Single(original.InspectSignatures().SignatureParts).Uri;
            }

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult signing = WordDocument.SignPackage(filePath, SecurityProvider, certificate);

            Assert.True(signing.Succeeded, string.Join(Environment.NewLine, signing.Details));
            Assert.Equal(2, signing.SignatureCount);
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                Assert.Null(package.ExtendedFilePropertiesPart?.Properties?.DigitalSignature);
            }
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult existing = Assert.Single(validation.Signatures, signature =>
                string.Equals(signature.SignaturePart.Uri, existingSignatureUri, System.StringComparison.OrdinalIgnoreCase));
            Assert.Equal(OfficePackageSignatureValidationState.Passed, existing.CryptographicStatus);
            Assert.All(existing.SignaturePart.SignedReferences.Where(reference => reference.IsPackagePartReference), reference =>
                Assert.Equal(OfficePackageSignatureValidationState.Passed, reference.DigestVerificationStatus));
            Assert.True(validation.IsCryptographicallyValid, DescribeFindings(validation));
        }

        [Fact]
        public void Test_DigitalSignature_SignPackageValidatesCreatedSignatureIndependentlyOfExistingInvalidSignature() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureCountersignedInvalidSignature.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Countersign a package containing an invalid signature");
                document.Save();
            }
            AddDigitalSignatureMetadata(filePath, CreateSignatureXml(digestValue: "T2ZmaWNlSU1P"));

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider, certificate);

            Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Details));
            Assert.Equal(2, result.SignatureCount);
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider);
            Assert.False(validation.IsCryptographicallyValid);
            OfficePackageSignaturePartValidationResult created = Assert.Single(validation.Signatures, signature =>
                string.Equals(signature.SignaturePart.Uri, result.SignaturePartUri, StringComparison.OrdinalIgnoreCase));
            Assert.Equal(OfficePackageSignatureValidationState.Passed, created.CryptographicStatus);
            Assert.NotEmpty(created.SignaturePart.SignedReferences);
            Assert.All(created.SignaturePart.SignedReferences, reference => {
                Assert.True(reference.IsPackagePartReference);
                Assert.True(reference.TargetPartExists);
                Assert.Equal(OfficePackageSignatureValidationState.Passed, reference.DigestVerificationStatus);
            });
        }

        [Fact]
        public void Test_DigitalSignature_ValidatesEmbeddedRfc3161TimestampAuthorityToken() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTimestamped.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Timestamped OPC package signature");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer, new OfficePackageSigningOptions {
                SignatureId = "OfficeIMOTimestampedSignature"
            }).Succeeded);
            AddRfc3161Timestamp(
                filePath,
                timestampCorrectSignatureValue: true,
                canonicalizationAlgorithm: SignedXml.XmlDsigExcC14NTransformUrl);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.TimestampStatus);
            Assert.Equal(SecurityValidationStatus.Valid, Assert.Single(signature.TimestampTokens).Status);
            Assert.True(validation.IsValidUnderPolicy, DescribeFindings(validation));
        }

        [Fact]
        public void Test_DigitalSignature_AcceptsWhitespaceWrappedTimestampAtDecodedByteLimit() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureWhitespaceTimestamp.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Whitespace-wrapped RFC 3161 timestamp token");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            int timestampBytes = AddRfc3161Timestamp(
                filePath,
                timestampCorrectSignatureValue: true,
                wrapTimestampBase64: true);

            OfficePackageSignatureValidationOptions options = TrustingSignatureValidationOptions();
            options.MaxTimestampBytes = timestampBytes;
            OfficePackageSignaturePartValidationResult signature = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, options).Signatures);

            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.TimestampStatus);
            Assert.Equal(SecurityValidationStatus.Valid, Assert.Single(signature.TimestampTokens).Status);
            Assert.True(signature.IsValidUnderPolicy, string.Join(Environment.NewLine, signature.Findings.Select(finding => finding.Code)));
        }

        [Theory]
        [InlineData(SignedXml.XmlDsigExcC14NTransformUrl, "WithoutComments")]
        [InlineData(SignedXml.XmlDsigExcC14NWithCommentsTransformUrl, "WithComments")]
        public void Test_DigitalSignature_HonorsExclusiveCanonicalizationInclusiveNamespacesForTimestamp(
            string canonicalizationAlgorithm,
            string fileSuffix) {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTimestampInclusiveNamespaces" + fileSuffix + ".docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Timestamped OPC package signature with an inclusive prefix list");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer, new OfficePackageSigningOptions {
                SignatureId = "OfficeIMOTimestampedInclusiveNamespacesSignature"
            }).Succeeded);
            AddRfc3161Timestamp(
                filePath,
                timestampCorrectSignatureValue: true,
                canonicalizationAlgorithm: canonicalizationAlgorithm,
                inclusiveNamespacesPrefixList: "proof");

            OfficePackageSignaturePartValidationResult signature = Assert.Single(WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions()).Signatures);

            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.TimestampStatus);
            Assert.Equal(SecurityValidationStatus.Valid, Assert.Single(signature.TimestampTokens).Status);
            Assert.True(signature.IsValidUnderPolicy, string.Join(Environment.NewLine, signature.Findings.Select(finding => finding.Code)));
        }

        [Fact]
        public void Test_DigitalSignature_HonorsInheritedXmlAttributesForInclusiveTimestampCanonicalization() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureTimestampInheritedXmlLanguage.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Timestamped OPC signature with inherited XML context");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer, new OfficePackageSigningOptions {
                SignatureId = "OfficeIMOTimestampedInheritedXmlLanguageSignature"
            }).Succeeded);
            AddRfc3161Timestamp(
                filePath,
                timestampCorrectSignatureValue: true,
                canonicalizationAlgorithm: SignedXml.XmlDsigC14NTransformUrl,
                inheritedXmlLanguage: "en-GB");

            OfficePackageSignaturePartValidationResult signature = Assert.Single(WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions()).Signatures);

            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.TimestampStatus);
            Assert.Equal(SecurityValidationStatus.Valid, Assert.Single(signature.TimestampTokens).Status);
        }

        [Fact]
        public void Test_DigitalSignature_RejectsTimestampWithMismatchedMessageImprint() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureBadTimestamp.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Mismatched RFC 3161 timestamp imprint");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            AddRfc3161Timestamp(filePath, timestampCorrectSignatureValue: false);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.TimestampStatus);
            Assert.False(validation.IsValidUnderPolicy);
            Assert.Contains(signature.Findings, finding => finding.Code == "TimestampImprintMismatch");
        }

        [Fact]
        public void Test_DigitalSignature_RejectsMalformedEmbeddedTimestampToken() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMalformedTimestamp.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Malformed RFC 3161 timestamp token");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            AddRfc3161Timestamp(filePath, timestampCorrectSignatureValue: true, timestampTokenText: "not-valid-base64!");

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.TimestampStatus);
            Assert.False(validation.IsValidUnderPolicy);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcTimestampMalformed");
        }

        [Fact]
        public void Test_DigitalSignature_RejectsOversizedTimestampBeforeDecoding() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureOversizedTimestamp.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Oversized RFC 3161 timestamp token");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            AddRfc3161Timestamp(filePath, timestampCorrectSignatureValue: true, timestampTokenText: new string('A', 512));

            OfficePackageSignatureValidationOptions options = TrustingSignatureValidationOptions();
            options.MaxTimestampBytes = 32;
            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.False(validation.IsValidUnderPolicy);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.TimestampStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcTimestampResourceLimitExceeded");
        }

        [Fact]
        public void Test_DigitalSignature_IgnoresTimestampLikeElementsOutsideXades() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnrelatedTimestampElement.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unrelated timestamp-like signed object");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            AddUnrelatedTimestampLikeObject(filePath);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.NotPresent, signature.TimestampStatus);
            Assert.DoesNotContain(signature.Findings, finding => finding.Code == "OpcTimestampMalformed");
        }

        [Fact]
        public void Test_DigitalSignature_IgnoresXadesTimestampForAnotherSignatureTarget() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnrelatedXadesTimestamp.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unrelated XAdES timestamp object");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            AddUnrelatedXadesTimestampObject(filePath);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.NotPresent, signature.TimestampStatus);
            Assert.DoesNotContain(signature.Findings, finding => finding.Code == "OpcTimestampMalformed");
        }

        [Fact]
        public void Test_DigitalSignature_SelectsTrustedCertificateFromEveryMatchingPublicKeyCandidate() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMatchingCertificateCandidates.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Matching signer certificate candidates");
                document.Save();
            }

            using RSA signingKey = RSA.Create(2048);
            using X509Certificate2 rejectedCertificate = CreateSelfSignedSigningCertificate(
                signingKey,
                "CN=OfficeIMO Rejected Matching Signer");
            using X509Certificate2 acceptedCertificate = CreateSelfSignedSigningCertificate(
                signingKey,
                "CN=OfficeIMO Accepted Matching Signer");
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, rejectedCertificate).Succeeded);
            AppendEmbeddedSignerCertificate(filePath, acceptedCertificate);

            var evaluatedSubjects = new List<string>();
            var options = new OfficePackageSignatureValidationOptions();
            options.CertificateValidation.DisableCertificateDownloads = false;
            options.CertificateValidation.ChainEvaluator = (certificate, _) => {
                evaluatedSubjects.Add(certificate.Subject);
                return certificate.Subject.Contains("Accepted Matching Signer", StringComparison.Ordinal);
            };

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(filePath, SecurityProvider, options);

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CertificateChainStatus);
            Assert.True(validation.IsValidUnderPolicy, DescribeFindings(validation));
            Assert.Contains(evaluatedSubjects, subject => subject.Contains("Rejected Matching Signer", StringComparison.Ordinal));
            Assert.Contains(evaluatedSubjects, subject => subject.Contains("Accepted Matching Signer", StringComparison.Ordinal));
        }

        [Fact]
        public void Test_DigitalSignature_RejectsUnsupportedTimestampCanonicalizationUnderPolicy() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnsupportedTimestampCanonicalization.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unsupported timestamp canonicalization");
                document.Save();
            }

            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            Assert.True(WordDocument.SignPackage(filePath, SecurityProvider, signer).Succeeded);
            AddRfc3161Timestamp(
                filePath,
                timestampCorrectSignatureValue: true,
                canonicalizationAlgorithm: "urn:officeimo:unsupported-canonicalization");

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Unsupported, signature.TimestampStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcTimestampCanonicalizationUnsupported");
            Assert.DoesNotContain(signature.Findings, finding => finding.Code == "OpcTimestampValidationFailed");
            Assert.True(validation.IsCryptographicallyValid);
            Assert.False(signature.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_SignPackageFailsWhenRequestedPartIsMissing() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureMissingRequestedPart.docx");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Package signing missing requested part proof");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions {
                    PartUris = new[] { "/word/document.xml", "/word/missing-part.xml" },
                    SignatureId = "OfficeIMOMissingPartSignature"
                });

            Assert.True(result.IsSupported);
            Assert.False(result.Succeeded);
            Assert.Equal(0, result.SignedPartCount);
            Assert.Contains(result.Details, detail => detail.Contains("/word/missing-part.xml", System.StringComparison.OrdinalIgnoreCase));
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_SelectiveSigningScopesPartRelationshipSelectors() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureSelectivePartRelationships.docx");
            string imagePath = Path.Combine(_directoryWithImages, "EvotecLogo.png");

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Package signing selective relationship proof");
                document.Save();
            }

            int documentPartRelationshipCount;
            int headerPartRelationshipCount;
            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, true)) {
                MainDocumentPart mainPart = package.MainDocumentPart!;
                HeaderPart headerPart = mainPart.AddNewPart<HeaderPart>();
                ImagePart imagePart = headerPart.AddImagePart(ImagePartType.Png);
                using (FileStream stream = File.OpenRead(imagePath)) {
                    imagePart.FeedData(stream);
                }

                headerPart.Header = new Header(new Paragraph(new Run(new Text("Header image relationship carrier"))));
                string headerRelationshipId = mainPart.GetIdOfPart(headerPart);
                Body body = mainPart.Document.Body!;
                SectionProperties sectionProperties = body.Elements<SectionProperties>().LastOrDefault()
                    ?? body.AppendChild(new SectionProperties());
                sectionProperties.Append(new HeaderReference { Type = HeaderFooterValues.Default, Id = headerRelationshipId });
                mainPart.Document.Save();

                documentPartRelationshipCount = mainPart.Parts.Count();
                headerPartRelationshipCount = headerPart.Parts.Count();
            }

            Assert.True(headerPartRelationshipCount > 0);

            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, SecurityProvider,
                certificate,
                new OfficePackageSigningOptions {
                    IncludePackageRelationships = false,
                    IncludePartRelationships = true,
                    PartUris = new[] { "/word/document.xml" },
                    SignatureId = "OfficeIMOSelectivePartSignature"
                });

            Assert.True(result.IsSupported);
            Assert.True(result.Succeeded, string.Join(Environment.NewLine, result.Details));
            Assert.Equal(1, result.SignedPartCount);
            Assert.Equal(documentPartRelationshipCount, result.SignedRelationshipSelectorCount);
            Assert.True(result.SignedRelationshipSelectorCount < documentPartRelationshipCount + headerPartRelationshipCount);
        }

        [Fact]
        public void Test_DigitalSignature_SignPackageRejectsDisposedCertificateWithoutChangingTheFile() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureDisposedCertificate.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Unavailable private-key provider");
                document.Save();
            }
            byte[] originalBytes = File.ReadAllBytes(filePath);
            X509Certificate2 certificate = CreateSelfSignedSigningCertificate();
            certificate.Dispose();

            Assert.ThrowsAny<Exception>(() => WordDocument.SignPackage(filePath, SecurityProvider, certificate));

            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));
        }

        private static byte[] CreateSignatureXml(
            string referenceUri = "/word/document.xml?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml",
            bool includeDigestValue = true,
            string? digestValue = null,
            string? transformAlgorithm = null,
            bool includeOpcSignatureTime = false,
            string? opcSignatureTimeValue = null,
            bool includeXadesSigningTime = false,
            string? xadesSigningTimeValue = null) {
            return Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo>" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"" + referenceUri + "\">" +
                (string.IsNullOrWhiteSpace(transformAlgorithm) ? string.Empty : "<Transforms><Transform Algorithm=\"" + transformAlgorithm + "\" /></Transforms>") +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" />" +
                (includeDigestValue ? "<DigestValue>" + (digestValue ?? "T2ZmaWNlSU1P") + "</DigestValue>" : string.Empty) +
                "</Reference>" +
                "</SignedInfo>" +
                "<KeyInfo><X509Data><X509SubjectName>CN=OfficeIMO Test</X509SubjectName></X509Data></KeyInfo>" +
                CreateSignatureTimestampXml(includeOpcSignatureTime, opcSignatureTimeValue, includeXadesSigningTime, xadesSigningTimeValue) +
                "</Signature>");
        }

        private static byte[] CreateSignatureXmlWithCertificates(params string[] certificates) {
            return Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo><SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"/word/document.xml?ContentType=application%2Fvnd.openxmlformats-officedocument.wordprocessingml.document.main%2Bxml\">" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" /><DigestValue>T2ZmaWNlSU1P</DigestValue></Reference>" +
                "</SignedInfo>" +
                "<KeyInfo><X509Data>" +
                string.Concat(certificates.Select(certificate => "<X509Certificate>" + certificate + "</X509Certificate>")) +
                "</X509Data></KeyInfo><SignatureValue>AA==</SignatureValue></Signature>");
        }

        private static string CreateSignatureTimestampXml(
            bool includeOpcSignatureTime,
            string? opcSignatureTimeValue,
            bool includeXadesSigningTime,
            string? xadesSigningTimeValue) {
            var builder = new StringBuilder();
            if (includeOpcSignatureTime) {
                builder.Append("<Object><SignatureProperties><SignatureProperty Target=\"#OfficeIMOTestSignature\">");
                builder.Append("<mdssi:SignatureTime xmlns:mdssi=\"http://schemas.openxmlformats.org/package/2006/digital-signature\">");
                builder.Append("<mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format>");
                builder.Append("<mdssi:Value>");
                builder.Append(opcSignatureTimeValue ?? "2026-06-30T08:15:30Z");
                builder.Append("</mdssi:Value>");
                builder.Append("</mdssi:SignatureTime>");
                builder.Append("</SignatureProperty></SignatureProperties></Object>");
            }

            if (includeXadesSigningTime) {
                builder.Append("<Object><xades:QualifyingProperties xmlns:xades=\"http://uri.etsi.org/01903/v1.3.2#\">");
                builder.Append("<xades:SignedProperties><xades:SignedSignatureProperties><xades:SigningTime>");
                builder.Append(xadesSigningTimeValue ?? "2026-06-30T08:16:30Z");
                builder.Append("</xades:SigningTime></xades:SignedSignatureProperties></xades:SignedProperties>");
                builder.Append("</xades:QualifyingProperties></Object>");
            }

            return builder.ToString();
        }

        private static string ComputePackagePartSha256Digest(string filePath, string partUri) {
            using WordprocessingDocument package = WordprocessingDocument.Open(filePath, false);
            OpenXmlPart part = package.Parts
                .Select(pair => pair.OpenXmlPart)
                .SelectMany(EnumerateParts)
                .First(part => part.Uri.ToString().Equals(partUri, System.StringComparison.OrdinalIgnoreCase));

            using Stream stream = part.GetStream(FileMode.Open, FileAccess.Read);
            using SHA256 sha256 = SHA256.Create();
            return System.Convert.ToBase64String(sha256.ComputeHash(stream));
        }

        private static IEnumerable<OpenXmlPart> EnumerateParts(OpenXmlPart part) {
            yield return part;

            foreach (IdPartPair child in part.Parts) {
                foreach (OpenXmlPart descendant in EnumerateParts(child.OpenXmlPart)) {
                    yield return descendant;
                }
            }
        }

        private static void AddDigitalSignatureMetadata(string filePath, byte[] signatureBytes, int signatureCount = 1) {
            using WordprocessingDocument package = WordprocessingDocument.Open(filePath, true);
            package.AddDigitalSignatureOriginPart();
            for (int i = 0; i < signatureCount; i++) {
                XmlSignaturePart signaturePart = package.DigitalSignatureOriginPart!.AddNewPart<XmlSignaturePart>();
                using var stream = new MemoryStream(signatureBytes);
                signaturePart.FeedData(stream);
            }

            ExtendedFilePropertiesPart appPart = package.ExtendedFilePropertiesPart ?? package.AddExtendedFilePropertiesPart();
            appPart.Properties ??= new DocumentFormat.OpenXml.ExtendedProperties.Properties();
            appPart.Properties.DigitalSignature = new DigitalSignature();
            appPart.Properties.Save();
        }

        private static void AddDigitalSignatureMetadata(string filePath, params byte[][] signatureParts) {
            using WordprocessingDocument package = WordprocessingDocument.Open(filePath, true);
            package.AddDigitalSignatureOriginPart();
            foreach (byte[] signatureBytes in signatureParts) {
                XmlSignaturePart signaturePart = package.DigitalSignatureOriginPart!.AddNewPart<XmlSignaturePart>();
                using var stream = new MemoryStream(signatureBytes);
                signaturePart.FeedData(stream);
            }

            ExtendedFilePropertiesPart appPart = package.ExtendedFilePropertiesPart ?? package.AddExtendedFilePropertiesPart();
            appPart.Properties ??= new DocumentFormat.OpenXml.ExtendedProperties.Properties();
            appPart.Properties.DigitalSignature = new DigitalSignature();
            appPart.Properties.Save();
        }

        private static X509Certificate2 CreateSelfSignedSigningCertificate(string subjectName = "CN=OfficeIMO Package Signing Test") {
            using RSA rsa = RSA.Create(2048);
            return CreateSelfSignedSigningCertificate(rsa, subjectName);
        }

        private static X509Certificate2 CreateSelfSignedSigningCertificate(RSA rsa, string subjectName) {
            var request = new CertificateRequest(
                subjectName,
                rsa,
                HashAlgorithmName.SHA256,
                RSASignaturePadding.Pkcs1);

            request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, critical: false));

            return request.CreateSelfSigned(
                DateTimeOffset.UtcNow.AddDays(-1),
                DateTimeOffset.UtcNow.AddDays(1));
        }

        private static OfficePackageSignatureValidationOptions TrustingSignatureValidationOptions() {
            var options = new OfficePackageSignatureValidationOptions();
            options.CertificateValidation.ChainEvaluator = static (_, _) => true;
            options.TimestampCertificateValidation.ChainEvaluator = static (_, _) => true;
            // .NET Framework cannot enforce the no-download chain policy, so trust stays indeterminate unless downloads are allowed.
            options.CertificateValidation.DisableCertificateDownloads = false;
            options.TimestampCertificateValidation.DisableCertificateDownloads = false;
            return options;
        }

        private static IEnumerable<OfficePackageSignatureReferenceInfo> AllSignedReferences(OfficePackageSignatureValidationReport report) =>
            report.SignatureInfo.SignatureParts.SelectMany(part => part.SignedReferences);

        private static IEnumerable<SecurityFinding> AllSignatureFindings(OfficePackageSignatureValidationReport report) =>
            report.Signatures.SelectMany(signature => signature.Findings);

        private static string DescribeFindings(OfficePackageSignatureValidationReport report) =>
            string.Join(Environment.NewLine, report.Findings);

        private static int AddRfc3161Timestamp(
            string filePath,
            bool timestampCorrectSignatureValue,
            string? timestampTokenText = null,
            string? canonicalizationAlgorithm = null,
            string? inclusiveNamespacesPrefixList = null,
            string? inheritedXmlLanguage = null,
            bool wrapTimestampBase64 = false) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", System.StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", System.StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", System.StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            var namespaceManager = new XmlNamespaceManager(signatureXml.NameTable);
            namespaceManager.AddNamespace("ds", "http://www.w3.org/2000/09/xmldsig#");
            XmlElement signature = signatureXml.DocumentElement!;
            XmlElement signatureValue = (XmlElement)signature.SelectSingleNode("ds:SignatureValue", namespaceManager)!;
            if (!string.IsNullOrWhiteSpace(inheritedXmlLanguage)) {
                XmlAttribute xmlLanguage = signatureXml.CreateAttribute("xml", "lang", "http://www.w3.org/XML/1998/namespace");
                xmlLanguage.Value = inheritedXmlLanguage!;
                signature.Attributes.Append(xmlLanguage);
            }
            if (!string.IsNullOrWhiteSpace(inclusiveNamespacesPrefixList)) {
                signatureValue.SetAttribute("xmlns:proof", "urn:officeimo:timestamp-proof");
            }
            byte[] timestampedValue = timestampCorrectSignatureValue
                ? CanonicalizeSignatureValue(signatureValue, canonicalizationAlgorithm, inclusiveNamespacesPrefixList)
                : Encoding.UTF8.GetBytes("not the XML signature value");
            byte[] timestampToken = CreateRfc3161TimestampToken(timestampedValue);

            XmlElement dataObject = signatureXml.CreateElement("ds", "Object", "http://www.w3.org/2000/09/xmldsig#");
            XmlElement qualifyingProperties = signatureXml.CreateElement("xades", "QualifyingProperties", "http://uri.etsi.org/01903/v1.3.2#");
            qualifyingProperties.SetAttribute("Target", "#" + signature.GetAttribute("Id"));
            XmlElement unsignedProperties = signatureXml.CreateElement("xades", "UnsignedProperties", qualifyingProperties.NamespaceURI);
            XmlElement unsignedSignatureProperties = signatureXml.CreateElement("xades", "UnsignedSignatureProperties", qualifyingProperties.NamespaceURI);
            XmlElement signatureTimeStamp = signatureXml.CreateElement("xades", "SignatureTimeStamp", qualifyingProperties.NamespaceURI);
            if (canonicalizationAlgorithm != null) {
                XmlElement canonicalizationMethod = signatureXml.CreateElement("ds", "CanonicalizationMethod", SignedXml.XmlDsigNamespaceUrl);
                canonicalizationMethod.SetAttribute("Algorithm", canonicalizationAlgorithm);
                if (!string.IsNullOrWhiteSpace(inclusiveNamespacesPrefixList)) {
                    XmlElement inclusiveNamespaces = signatureXml.CreateElement(
                        "ec",
                        "InclusiveNamespaces",
                        SignedXml.XmlDsigExcC14NTransformUrl);
                    inclusiveNamespaces.SetAttribute("PrefixList", inclusiveNamespacesPrefixList);
                    canonicalizationMethod.AppendChild(inclusiveNamespaces);
                }
                signatureTimeStamp.AppendChild(canonicalizationMethod);
            }
            XmlElement encapsulated = signatureXml.CreateElement("xades", "EncapsulatedTimeStamp", qualifyingProperties.NamespaceURI);
            encapsulated.InnerText = timestampTokenText ?? System.Convert.ToBase64String(
                timestampToken,
                wrapTimestampBase64 ? Base64FormattingOptions.InsertLineBreaks : Base64FormattingOptions.None);
            signatureTimeStamp.AppendChild(encapsulated);
            unsignedSignatureProperties.AppendChild(signatureTimeStamp);
            unsignedProperties.AppendChild(unsignedSignatureProperties);
            qualifyingProperties.AppendChild(unsignedProperties);
            dataObject.AppendChild(qualifyingProperties);
            signature.AppendChild(dataObject);

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
            return timestampToken.Length;
        }

        private static void AddUnrelatedTimestampLikeObject(string filePath) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", System.StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", System.StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", System.StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            XmlElement dataObject = signatureXml.CreateElement("ds", "Object", SignedXml.XmlDsigNamespaceUrl);
            XmlElement unrelated = signatureXml.CreateElement("custom", "EncapsulatedTimeStamp", "urn:officeimo:business-data");
            unrelated.InnerText = "not-an-rfc3161-token";
            dataObject.AppendChild(unrelated);
            signatureXml.DocumentElement!.AppendChild(dataObject);

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
        }

        private static void AddUnrelatedXadesTimestampObject(string filePath) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            const string xadesNamespace = "http://uri.etsi.org/01903/v1.3.2#";
            XmlElement dataObject = signatureXml.CreateElement("ds", "Object", SignedXml.XmlDsigNamespaceUrl);
            XmlElement qualifyingProperties = signatureXml.CreateElement("xades", "QualifyingProperties", xadesNamespace);
            qualifyingProperties.SetAttribute("Target", "#UnrelatedNestedSignature");
            XmlElement unsignedProperties = signatureXml.CreateElement("xades", "UnsignedProperties", xadesNamespace);
            XmlElement unsignedSignatureProperties = signatureXml.CreateElement("xades", "UnsignedSignatureProperties", xadesNamespace);
            XmlElement signatureTimeStamp = signatureXml.CreateElement("xades", "SignatureTimeStamp", xadesNamespace);
            XmlElement token = signatureXml.CreateElement("xades", "EncapsulatedTimeStamp", xadesNamespace);
            token.InnerText = "not-valid-base64!";
            signatureTimeStamp.AppendChild(token);
            unsignedSignatureProperties.AppendChild(signatureTimeStamp);
            unsignedProperties.AppendChild(unsignedSignatureProperties);
            qualifyingProperties.AppendChild(unsignedProperties);
            dataObject.AppendChild(qualifyingProperties);
            signatureXml.DocumentElement!.AppendChild(dataObject);

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
        }

        private static void AppendEmbeddedSignerCertificate(string filePath, X509Certificate2 certificate) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            var namespaceManager = new XmlNamespaceManager(signatureXml.NameTable);
            namespaceManager.AddNamespace("ds", SignedXml.XmlDsigNamespaceUrl);
            XmlElement x509Data = (XmlElement)signatureXml.SelectSingleNode("/ds:Signature/ds:KeyInfo/ds:X509Data", namespaceManager)!;
            XmlElement encodedCertificate = signatureXml.CreateElement("ds", "X509Certificate", SignedXml.XmlDsigNamespaceUrl);
            encodedCertificate.InnerText = Convert.ToBase64String(certificate.Export(X509ContentType.Cert));
            x509Data.AppendChild(encodedCertificate);

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
        }

        private static void TamperSignedPackageObject(string filePath) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", System.StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", System.StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", System.StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            var namespaceManager = new XmlNamespaceManager(signatureXml.NameTable);
            namespaceManager.AddNamespace("ds", SignedXml.XmlDsigNamespaceUrl);
            XmlElement manifest = (XmlElement)signatureXml.SelectSingleNode("/ds:Signature/ds:Object/ds:Manifest", namespaceManager)!;
            manifest.SetAttribute("tampered", "true");

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
        }

        private static void AddUnsupportedSignedInfoTransform(string filePath) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", System.StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", System.StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", System.StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            var namespaceManager = new XmlNamespaceManager(signatureXml.NameTable);
            namespaceManager.AddNamespace("ds", SignedXml.XmlDsigNamespaceUrl);
            XmlElement reference = (XmlElement)signatureXml.SelectSingleNode("/ds:Signature/ds:SignedInfo/ds:Reference", namespaceManager)!;
            XmlElement transforms = signatureXml.CreateElement("ds", "Transforms", SignedXml.XmlDsigNamespaceUrl);
            XmlElement transform = signatureXml.CreateElement("ds", "Transform", SignedXml.XmlDsigNamespaceUrl);
            transform.SetAttribute("Algorithm", SignedXml.XmlDsigXsltTransformUrl);
            transforms.AppendChild(transform);
            reference.PrependChild(transforms);

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
        }

        private static void SetSignedInfoCanonicalizationMethod(string filePath, string algorithm) {
            using var archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry signatureEntry = archive.Entries.Single(entry =>
                entry.FullName.Contains("_xmlsignatures", System.StringComparison.OrdinalIgnoreCase) &&
                entry.FullName.EndsWith(".xml", System.StringComparison.OrdinalIgnoreCase) &&
                !entry.FullName.Contains("_rels", System.StringComparison.OrdinalIgnoreCase));
            var signatureXml = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            using (Stream source = signatureEntry.Open()) {
                signatureXml.Load(source);
            }

            var namespaceManager = new XmlNamespaceManager(signatureXml.NameTable);
            namespaceManager.AddNamespace("ds", SignedXml.XmlDsigNamespaceUrl);
            XmlElement canonicalization = (XmlElement)signatureXml.SelectSingleNode(
                "/ds:Signature/ds:SignedInfo/ds:CanonicalizationMethod",
                namespaceManager)!;
            canonicalization.SetAttribute("Algorithm", algorithm);

            using Stream destination = signatureEntry.Open();
            destination.SetLength(0);
            signatureXml.Save(destination);
        }

        private static byte[] CanonicalizeSignatureValue(
            XmlElement signatureValue,
            string? algorithm,
            string? inclusiveNamespacesPrefixList = null) {
            var input = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            XmlElement imported = (XmlElement)input.ImportNode(signatureValue, deep: true);
            var inheritedNames = new HashSet<string>(StringComparer.Ordinal);
            bool includeInheritedXmlAttributes =
                string.IsNullOrWhiteSpace(algorithm) ||
                algorithm == SignedXml.XmlDsigC14NTransformUrl ||
                algorithm == SignedXml.XmlDsigC14NWithCommentsTransformUrl;
            for (XmlElement? ancestor = signatureValue; ancestor != null; ancestor = ancestor.ParentNode as XmlElement) {
                foreach (XmlAttribute attribute in ancestor.Attributes) {
                    bool isNamespace = attribute.Prefix == "xmlns" || attribute.Name == "xmlns";
                    bool isInheritedXmlAttribute = includeInheritedXmlAttributes &&
                        attribute.NamespaceURI == "http://www.w3.org/XML/1998/namespace";
                    if (!isNamespace && !isInheritedXmlAttribute) continue;
                    string attributeKey = attribute.NamespaceURI + "\0" + attribute.LocalName;
                    if (!inheritedNames.Add(attributeKey) || imported.HasAttribute(attribute.LocalName, attribute.NamespaceURI)) continue;
                    imported.Attributes.Append((XmlAttribute)input.ImportNode(attribute, deep: true));
                }
            }
            input.AppendChild(imported);
            Transform transform;
            if (algorithm == SignedXml.XmlDsigExcC14NTransformUrl ||
                algorithm == SignedXml.XmlDsigExcC14NWithCommentsTransformUrl) {
                transform = new XmlDsigExcC14NTransform(
                    includeComments: algorithm == SignedXml.XmlDsigExcC14NWithCommentsTransformUrl) {
                    InclusiveNamespacesPrefixList = inclusiveNamespacesPrefixList
                };
            } else {
                transform = new XmlDsigC14NTransform();
            }
            transform.LoadInput(input);
            using Stream canonical = (Stream)transform.GetOutput(typeof(Stream));
            using var output = new MemoryStream();
            canonical.CopyTo(output);
            return output.ToArray();
        }

        private static byte[] CreateRfc3161TimestampToken(byte[] timestampedData) {
            using X509Certificate2 certificate = CreateTimestampCertificate();
            using RSA rsa = certificate.GetRSAPrivateKey() ?? throw new System.InvalidOperationException();
            Org.BouncyCastle.X509.X509Certificate bcCertificate =
                Org.BouncyCastle.Security.DotNetUtilities.FromX509Certificate(certificate);
            Org.BouncyCastle.Crypto.AsymmetricKeyParameter privateKey =
                Org.BouncyCastle.Security.DotNetUtilities.GetRsaKeyPair(rsa).Private;
            var signerFactory = new Org.BouncyCastle.Crypto.Operators.Asn1SignatureFactory("SHA256WITHRSA", privateKey);
            Org.BouncyCastle.Cms.SignerInfoGenerator signer =
                new Org.BouncyCastle.Cms.SignerInfoGeneratorBuilder().Build(signerFactory, bcCertificate);
            var generator = new Org.BouncyCastle.Tsp.TimeStampTokenGenerator(
                signer,
                Org.BouncyCastle.Crypto.Operators.Asn1DigestFactory.Get("SHA256"),
                new Org.BouncyCastle.Asn1.DerObjectIdentifier("1.3.6.1.4.1.59069.1.1"),
                isIssuerSerialIncluded: true);
            generator.SetCertificates(new SingleCertificateStore(bcCertificate));
            var requestGenerator = new Org.BouncyCastle.Tsp.TimeStampRequestGenerator();
            requestGenerator.SetCertReq(true);
            byte[] imprint = Org.BouncyCastle.Security.DigestUtilities.CalculateDigest("SHA256", timestampedData);
            Org.BouncyCastle.Tsp.TimeStampRequest request = requestGenerator.Generate(
                Org.BouncyCastle.Tsp.TspAlgorithms.Sha256,
                imprint);
            return generator.Generate(request, Org.BouncyCastle.Math.BigInteger.One, System.DateTime.UtcNow).GetEncoded();
        }

        private static X509Certificate2 CreateTimestampCertificate() {
            using RSA rsa = RSA.Create(2048);
            var request = new CertificateRequest(
                "CN=OfficeIMO Word Test TSA",
                rsa,
                HashAlgorithmName.SHA256,
                RSASignaturePadding.Pkcs1);
            request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, critical: true));
            request.CertificateExtensions.Add(new X509EnhancedKeyUsageExtension(
                new OidCollection { new Oid("1.3.6.1.5.5.7.3.8") },
                critical: true));
            request.CertificateExtensions.Add(new X509SubjectKeyIdentifierExtension(request.PublicKey, critical: false));
            return request.CreateSelfSigned(System.DateTimeOffset.UtcNow.AddMinutes(-5), System.DateTimeOffset.UtcNow.AddDays(1));
        }

        private sealed class SingleCertificateStore :
            Org.BouncyCastle.Utilities.Collections.IStore<Org.BouncyCastle.X509.X509Certificate> {
            private readonly Org.BouncyCastle.X509.X509Certificate _certificate;

            internal SingleCertificateStore(Org.BouncyCastle.X509.X509Certificate certificate) {
                _certificate = certificate;
            }

            public System.Collections.Generic.IEnumerable<Org.BouncyCastle.X509.X509Certificate> EnumerateMatches(
                Org.BouncyCastle.Utilities.Collections.ISelector<Org.BouncyCastle.X509.X509Certificate> selector) {
                if (selector == null || selector.Match(_certificate)) yield return _certificate;
            }
        }

        private static bool? ReadDisableCertificateDownloads(X509ChainPolicy policy) {
            System.Reflection.PropertyInfo? property = typeof(X509ChainPolicy).GetProperty("DisableCertificateDownloads");
            object? value = property?.GetValue(policy, null);
            return value is bool result ? result : null;
        }
    }
}
