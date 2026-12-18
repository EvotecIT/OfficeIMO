using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Security;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData(32, false)]
        [InlineData(33, true)]
        public void Test_DigitalSignature_ChecksTheDecodedTimestampLengthBeforeVerification(int tokenBytes, bool exceedsLimit) {
            string filePath = CreateSignedTestDocument("WordDigitalSignatureDecodedTimestampLength" + tokenBytes + ".docx");
            var token = new byte[tokenBytes];
            for (int i = 0; i < token.Length; i++) token[i] = (byte)(i + 1);
            AddRfc3161Timestamp(filePath, timestampCorrectSignatureValue: true, timestampTokenText: System.Convert.ToBase64String(token));
            OfficePackageSignatureValidationOptions options = TrustingSignatureValidationOptions();
            options.MaxTimestampBytes = 32;

            OfficePackageSignaturePartValidationResult signature = Assert.Single(
                WordDocument.ValidateSignatures(filePath, SecurityProvider, options).Signatures);

            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.TimestampStatus);
            Assert.Equal(exceedsLimit, signature.Findings.Any(finding => finding.Code == "OpcTimestampResourceLimitExceeded"));
            if (!exceedsLimit) Assert.Single(signature.TimestampTokens);
        }

        [Fact]
        public void Test_DigitalSignature_ReportsTimestampCanonicalizationWithoutAlgorithmAsMalformed() {
            string filePath = CreateSignedTestDocument("WordDigitalSignatureTimestampBlankCanonicalization.docx");
            AddRfc3161Timestamp(filePath, timestampCorrectSignatureValue: false, canonicalizationAlgorithm: string.Empty);

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, SecurityProvider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Failed, signature.TimestampStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcTimestampMalformed");
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_KeepsSignatureMathWhenTheProviderCannotVerifyTimestamps() {
            string filePath = CreateSignedTestDocument("WordDigitalSignatureProviderTimestampUnsupported.docx");
            AddRfc3161Timestamp(filePath, timestampCorrectSignatureValue: true);
            var provider = new FailingSecurityProvider { VerifyTimestampFailure = new NotSupportedException("No RFC 3161 support.") };

            OfficePackageSignatureValidationReport validation = WordDocument.ValidateSignatures(
                filePath, provider, TrustingSignatureValidationOptions());

            OfficePackageSignaturePartValidationResult signature = Assert.Single(validation.Signatures);
            Assert.Equal(OfficePackageSignatureValidationState.Passed, signature.CryptographicStatus);
            Assert.Equal(OfficePackageSignatureValidationState.Unsupported, signature.TimestampStatus);
            Assert.Contains(signature.Findings, finding => finding.Code == "OpcTimestampVerificationUnsupported");
            Assert.True(validation.IsCryptographicallyValid);
            Assert.False(validation.IsValidUnderPolicy);
        }

        [Fact]
        public void Test_DigitalSignature_RejectsInvalidValidationOptionsBeforeReadingTheStream() {
            string filePath = CreateSignedTestDocument("WordDigitalSignatureOptionsBeforeStream.docx");
            using var stream = new MemoryStream(File.ReadAllBytes(filePath));
            var options = new OfficePackageSignatureValidationOptions { MaxTimestampTokens = 0 };

            Assert.Throws<ArgumentOutOfRangeException>(() => WordDocument.ValidateSignatures(stream, SecurityProvider, options));

            Assert.Equal(0, stream.Position);
            Assert.True(WordDocument.ValidateSignatures(stream, SecurityProvider, TrustingSignatureValidationOptions()).IsCryptographicallyValid);
        }

        [Fact]
        public void Test_DigitalSignature_CountersigningIgnoresTheBudgetUsedByABrokenExistingSignature() {
            string controlPath = CreateSignedTestDocument("WordDigitalSignatureReadbackBudgetControl.docx");
            long oneSignatureBytes = WordDocument.ValidateSignatures(controlPath, SecurityProvider, TrustingSignatureValidationOptions())
                .SignatureInfo.InspectionBytes;
            string filePath = CreateSignedTestDocument("WordDigitalSignatureReadbackBudget.docx");
            ReplaceSignaturePartContent(filePath, "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                new string('x', checked((int)oneSignatureBytes)));
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate("CN=OfficeIMO Countersigner");

            OfficePackageSigningResult countersigned = WordDocument.SignPackage(filePath, SecurityProvider, signer,
                new OfficePackageSigningOptions { MaxTotalDigestBytes = oneSignatureBytes + 4096 });

            Assert.True(countersigned.Succeeded, string.Join(" | ", countersigned.Details));
            Assert.Equal(2, countersigned.SignatureCount);
        }

        [Fact]
        public void Test_DigitalSignature_ReturnsProviderSigningFailuresInTheResult() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureProviderFormatFailure.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Provider failure");
                document.Save();
            }
            byte[] original = File.ReadAllBytes(filePath);
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            var provider = new FailingSecurityProvider { CreateXmlSignatureFailure = new FormatException("Malformed key container.") };

            OfficePackageSigningResult result = WordDocument.SignPackage(filePath, provider, signer);

            Assert.False(result.Succeeded);
            Assert.Contains(result.Details, detail => detail.Contains("Malformed key container.", StringComparison.Ordinal));
            Assert.Equal(original, File.ReadAllBytes(filePath));
        }

        [Fact]
        public void Test_DigitalSignature_ReportsAnUnreadablePackageInsteadOfCallingItMissing() {
            string filePath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnreadable.docm");
            string vbaPath = Path.Combine(_directoryWithFiles, "WordDigitalSignatureUnreadable.vba.bin");
            CreateDummyVba(vbaPath, "Module1");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.SetVbaProjectBytes(File.ReadAllBytes(vbaPath));
                document.Save();
            }
            if (!TryMakeUnreadable(filePath)) return;
            try {
                using X509Certificate2 signer = CreateSelfSignedSigningCertificate();

                OfficePackageSigningResult package = WordDocument.SignPackage(filePath, SecurityProvider, signer);
                OfficeVbaSigningResult vba = WordDocument.SignVbaProject(filePath, SecurityProvider, signer);

                Assert.False(package.Succeeded);
                Assert.Contains(package.Details, detail => detail.Contains("could not be opened", StringComparison.Ordinal));
                Assert.False(vba.Succeeded);
                Assert.Contains(vba.Findings, finding => finding.Code == "VbaSigningSourceUnavailable");
            } finally {
                MakeReadable(filePath);
            }
        }

        [Fact]
        public void VbaSignatureValidationRequiresTheV3ProfileUnlessPolicyAllowsOlderProfiles() {
            string filePath = CreateSignableMacroDocument("VbaSignatureV3Policy");
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate("CN=OfficeIMO VBA Policy");
            OfficeVbaSigningOptions signing = TrustingVbaOptions();
            AssertVbaSigned(WordDocument.SignVbaProject(filePath, SecurityProvider, signer, signing));
            RemoveVbaSignatureProfile(filePath, "vbaProjectSignatureV3");

            OfficeVbaSignatureValidationResult required = WordDocument.ValidateVbaSignatures(filePath, SecurityProvider, TrustingVbaOptions());
            OfficeVbaSignatureInspectionOptions agileAllowed = TrustingVbaOptions();
            agileAllowed.RequireV3Signature = false;
            OfficeVbaSignatureValidationResult allowed = WordDocument.ValidateVbaSignatures(filePath, SecurityProvider, agileAllowed);

            Assert.False(required.SignatureInfo.HasV3Signature);
            Assert.False(required.IsValidUnderPolicy);
            Assert.Contains(required.Findings, finding => finding.Code == "VbaV3SignatureRequired");
            Assert.True(allowed.IsValidUnderPolicy, string.Join(" | ", allowed.Findings.Select(finding => finding.Code + ": " + finding.Message)));
        }

        [Fact]
        public void VbaSignatureValidationCanRequireAVerifiedTimestamp() {
            string filePath = CreateSignableMacroDocument("VbaSignatureTimestampPolicy");
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate("CN=OfficeIMO VBA Timestamp Policy");
            AssertVbaSigned(WordDocument.SignVbaProject(filePath, SecurityProvider, signer, TrustingVbaOptions()));
            OfficeVbaSignatureInspectionOptions timestampRequired = TrustingVbaOptions();
            timestampRequired.RequireTimestamp = true;

            OfficeVbaSignatureValidationResult withoutRequirement = WordDocument.ValidateVbaSignatures(filePath, SecurityProvider, TrustingVbaOptions());
            OfficeVbaSignatureValidationResult withRequirement = WordDocument.ValidateVbaSignatures(filePath, SecurityProvider, timestampRequired);

            Assert.True(withoutRequirement.IsValidUnderPolicy,
                string.Join(" | ", withoutRequirement.Findings.Select(finding => finding.Code + ": " + finding.Message)));
            Assert.False(withRequirement.IsValidUnderPolicy);
            Assert.Contains(withRequirement.Findings, finding => finding.Code == "VbaTimestampRequired");
        }

        private string CreateSignedTestDocument(string fileName) {
            string filePath = Path.Combine(_directoryWithFiles, fileName);
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Signed: " + fileName);
                document.Save();
            }
            using X509Certificate2 signer = CreateSelfSignedSigningCertificate();
            OfficePackageSigningResult signed = WordDocument.SignPackage(filePath, SecurityProvider, signer);
            Assert.True(signed.Succeeded, string.Join(" | ", signed.Details));
            return filePath;
        }

        private string CreateSignableMacroDocument(string name) {
            string filePath = Path.Combine(_directoryWithFiles, name + ".docm");
            string vbaPath = Path.Combine(_directoryWithFiles, name + ".vba.bin");
            OfficeVbaProject project = OfficeVbaProject.Create();
            project.AddModule("Module1", "Sub Run()\r\nEnd Sub\r\n");
            File.WriteAllBytes(vbaPath, project.Write().ToBytes());
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph(name);
                document.SetVbaProjectBytes(File.ReadAllBytes(vbaPath));
                document.Save();
            }
            return filePath;
        }

        private static void AssertVbaSigned(OfficeVbaSigningResult result) =>
            Assert.True(result.Succeeded, string.Join(" | ", result.Findings.Select(finding => finding.Code + ": " + finding.Message)));

        private static OfficeVbaSigningOptions TrustingVbaOptions() {
            var options = new OfficeVbaSigningOptions();
            options.CmsVerification.CertificateValidation.ChainEvaluator = static (_, _) => true;
            options.CmsVerification.CertificateValidation.DisableCertificateDownloads = false;
            return options;
        }

        private static void ReplaceSignaturePartContent(string filePath, string content) {
            using ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            ZipArchiveEntry entry = archive.Entries.Single(item =>
                item.FullName.StartsWith("_xmlsignatures/", StringComparison.OrdinalIgnoreCase) &&
                item.FullName.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) &&
                !item.FullName.Contains("origin", StringComparison.OrdinalIgnoreCase));
            string name = entry.FullName;
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open());
            writer.Write(content);
        }

        private static void RemoveVbaSignatureProfile(string filePath, string partName) {
            using ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            archive.Entries.Single(entry => entry.FullName.EndsWith("/" + partName + ".bin", StringComparison.OrdinalIgnoreCase)).Delete();
            RewriteXml(archive, archive.Entries.Single(entry =>
                entry.FullName.EndsWith("_rels/vbaProject.bin.rels", StringComparison.OrdinalIgnoreCase)).FullName,
                document => document.Root!.Elements().Where(element =>
                    ((string?)element.Attribute("Target"))?.EndsWith(partName + ".bin", StringComparison.OrdinalIgnoreCase) == true));
            RewriteXml(archive, "[Content_Types].xml", document => document.Root!.Elements().Where(element =>
                ((string?)element.Attribute("PartName"))?.EndsWith("/" + partName + ".bin", StringComparison.OrdinalIgnoreCase) == true));

            static void RewriteXml(ZipArchive archive, string name, Func<XDocument, IEnumerable<XElement>> remove) {
                ZipArchiveEntry entry = archive.GetEntry(name)!;
                XDocument document;
                using (Stream stream = entry.Open()) document = XDocument.Load(stream);
                foreach (XElement element in remove(document).ToList()) element.Remove();
                entry.Delete();
                using Stream output = archive.CreateEntry(name).Open();
                document.Save(output);
            }
        }

        private static bool TryMakeUnreadable(string filePath) {
#if NET
            if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows)) return false;
            File.SetUnixFileMode(filePath, UnixFileMode.None);
            try {
                using (File.OpenRead(filePath)) { }
                // Running as root: permissions don't stop the read, so there is nothing to check.
                MakeReadable(filePath);
                return false;
            } catch (UnauthorizedAccessException) {
                return true;
            }
#else
            return false;
#endif
        }

        private static void MakeReadable(string filePath) {
#if NET
            File.SetUnixFileMode(filePath, UnixFileMode.UserRead | UnixFileMode.UserWrite);
#endif
        }
    }
}
