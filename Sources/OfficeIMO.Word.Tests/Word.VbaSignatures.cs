using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Security;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Theory]
        [InlineData("docm")]
        [InlineData("dotm")]
        public void VbaSignatureValidationReportsUnsignedProjectInMacroEnabledWordFormats(string extension) {
            string filePath = CreateMacroEnabledTestDocument("VbaSignatureUnsigned." + extension);

            OfficeVbaSignatureValidationResult result = WordDocument.ValidateVbaSignatures(filePath, SecurityProvider);

            Assert.True(result.SignatureInfo.IsMacroEnabledFormat);
            Assert.True(result.SignatureInfo.HasMacroProject);
            Assert.Empty(result.SignatureInfo.Signatures);
            Assert.Equal(64, result.SignatureInfo.MacroProjectSha256!.Length);
            Assert.False(result.IsValidUnderPolicy);
            Assert.Contains(result.Findings, finding => finding.Code == "VbaSignatureNotPresent");
        }

        [Fact]
        public void VbaSignatureValidationReturnsStructuredPackageByteLimitFailure() {
            string filePath = CreateMacroEnabledTestDocument("VbaSignaturePackageByteLimit.docm");
            var options = new OfficeVbaSignatureInspectionOptions();
            options.Package.MaxPackageBytes = new FileInfo(filePath).Length - 1;

            OfficeVbaSignatureValidationResult result = WordDocument.ValidateVbaSignatures(filePath, SecurityProvider, options);

            Assert.False(result.IsValidUnderPolicy);
            Assert.Contains(result.Findings, finding => finding.Code == "package-byte-limit-exceeded");
        }

        [Fact]
        public void VbaSigningKeepsPackageSignedDocumentUnchangedUnlessInvalidationIsAllowed() {
            string filePath = Path.Combine(_directoryWithFiles, "VbaSigningPackageSignaturePolicy.docm");
            string vbaPath = Path.Combine(_directoryWithFiles, "VbaSigningPackageSignaturePolicy.vba.bin");
            OfficeVbaProject project = OfficeVbaProject.Create();
            project.AddModule("Module1", "Sub Run()\r\nEnd Sub\r\n");
            File.WriteAllBytes(vbaPath, project.Write().ToBytes());
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Package-signed macro document");
                document.SetVbaProjectBytes(File.ReadAllBytes(vbaPath));
                document.Save();
            }
            AddDigitalSignatureMetadata(filePath, CreateSignatureXml());
            byte[] originalBytes = File.ReadAllBytes(filePath);
            using X509Certificate2 certificate = CreateSelfSignedSigningCertificate("CN=OfficeIMO VBA Signing Test");
            var options = new OfficeVbaSigningOptions();
            options.CmsVerification.CertificateValidation.ChainEvaluator = static (_, _) => true;
            options.CmsVerification.CertificateValidation.DisableCertificateDownloads = false;

            OfficeVbaSigningResult blocked = WordDocument.SignVbaProject(filePath, SecurityProvider, certificate, options);

            Assert.False(blocked.Succeeded);
            Assert.Contains(blocked.Findings, finding => finding.Code == "existing-package-signature-invalidation-blocked");
            Assert.Equal(originalBytes, File.ReadAllBytes(filePath));

            options.AllowPackageSignatureInvalidation = true;
            OfficeVbaSigningResult allowed = WordDocument.SignVbaProject(filePath, SecurityProvider, certificate, options);

            Assert.True(allowed.Succeeded, string.Join(" | ", allowed.Findings.Select(finding => finding.Code + ": " + finding.Message)));
            Assert.Equal(3, WordDocument.ValidateVbaSignatures(filePath, SecurityProvider, options).SignatureInfo.Signatures.Count);
        }

        private string CreateMacroEnabledTestDocument(string fileName) {
            string vbaPath = Path.Combine(_directoryWithFiles, Path.GetFileNameWithoutExtension(fileName) + ".vba.bin");
            string filePath = Path.Combine(_directoryWithFiles, fileName);
            CreateDummyVba(vbaPath, "Module1");
            using (WordDocument document = WordDocument.Create(filePath)) {
                document.SetVbaProjectBytes(File.ReadAllBytes(vbaPath));
                document.Save();
            }
            return filePath;
        }
    }
}
