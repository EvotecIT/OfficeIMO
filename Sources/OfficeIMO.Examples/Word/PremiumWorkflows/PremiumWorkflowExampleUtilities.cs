using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Examples.Utils;
using OfficeIMO.Word;

namespace OfficeIMO.Examples.Word {
    internal static class PremiumWorkflowExampleUtilities {
        internal static void AddSyntheticSignatureMetadata(string filePath) {
            byte[] signatureBytes = Encoding.UTF8.GetBytes(
                "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\">" +
                "<SignedInfo>" +
                "<SignatureMethod Algorithm=\"http://www.w3.org/2001/04/xmldsig-more#rsa-sha256\" />" +
                "<Reference URI=\"/word/document.xml\">" +
                "<DigestMethod Algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\" />" +
                "<DigestValue>T2ZmaWNlSU1P</DigestValue>" +
                "</Reference>" +
                "</SignedInfo>" +
                "<KeyInfo><X509Data><X509SubjectName>CN=OfficeIMO Example</X509SubjectName></X509Data></KeyInfo>" +
                "<Object><SignatureProperties><SignatureProperty Target=\"#OfficeIMOExampleSignature\">" +
                "<mdssi:SignatureTime xmlns:mdssi=\"http://schemas.openxmlformats.org/package/2006/digital-signature\">" +
                "<mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format>" +
                "<mdssi:Value>2026-06-30T08:15:30Z</mdssi:Value>" +
                "</mdssi:SignatureTime>" +
                "</SignatureProperty></SignatureProperties></Object>" +
                "</Signature>");

            using ZipArchive archive = ZipFile.Open(filePath, ZipArchiveMode.Update);
            PackageParts.AddPart(archive, null, SignatureRelationshipTypePrefix + "origin", OriginPartName,
                "application/vnd.openxmlformats-package.digital-signature-origin", Array.Empty<byte>());
            PackageParts.AddPart(archive, OriginPartName, SignatureRelationshipTypePrefix + "signature", "/_xmlsignatures/sig1.xml",
                "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml", signatureBytes);

            // Application signature metadata: <DigSig><vt:blob/></DigSig> in the extended properties part.
            if (PackageParts.ReadXml(archive, ExtendedPropertiesPartName) == null) {
                PackageParts.AddPart(archive, null, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties",
                    ExtendedPropertiesPartName, "application/vnd.openxmlformats-officedocument.extended-properties+xml",
                    Encoding.UTF8.GetBytes("<Properties xmlns=\"" + ExtendedProperties.NamespaceName + "\" xmlns:vt=\"" + VariantTypes.NamespaceName + "\" />"));
            }
            XDocument app = PackageParts.ReadXml(archive, ExtendedPropertiesPartName)!;
            XElement properties = app.Root!;
            properties.Elements(ExtendedProperties + "DigSig").Remove();
            var digitalSignature = new XElement(ExtendedProperties + "DigSig",
                new XElement(VariantTypes + "blob", Convert.ToBase64String(signatureBytes)));
            // DigSig comes before Application, AppVersion and DocSecurity in the schema order.
            XElement? following = properties.Elements().FirstOrDefault(element =>
                element.Name == ExtendedProperties + "Application" || element.Name == ExtendedProperties + "AppVersion"
                || element.Name == ExtendedProperties + "DocSecurity");
            if (following != null) following.AddBeforeSelf(digitalSignature);
            else properties.Add(digitalSignature);
            PackageParts.WriteXml(archive, ExtendedPropertiesPartName, app);
        }

        private const string SignatureRelationshipTypePrefix = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/";
        private const string OriginPartName = "/_xmlsignatures/origin.sigs";
        private const string ExtendedPropertiesPartName = "/docProps/app.xml";
        private static readonly XNamespace ExtendedProperties = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
        private static readonly XNamespace VariantTypes = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";

        internal static void WriteSignaturePreflightReport(string path, OfficeIMO.Security.OfficePackageSignatureValidationReport validationReport, string savePolicyMessage) {
            OfficeIMO.Security.OfficePackageSignatureInfo signatureInfo = validationReport.SignatureInfo;
            var builder = new StringBuilder();
            builder.AppendLine("# Signature Preflight");
            builder.AppendLine();
            builder.AppendLine("- Has signatures: " + signatureInfo.HasSignatures);
            builder.AppendLine("- Has signature origin part: " + signatureInfo.HasDigitalSignatureOriginPart);
            builder.AppendLine("- Has application signature metadata: " + signatureInfo.HasApplicationSignatureMetadata);
            builder.AppendLine("- Signature parts: " + signatureInfo.SignatureParts.Count);
            builder.AppendLine("- Cryptographically valid: " + validationReport.IsCryptographicallyValid);
            builder.AppendLine("- Valid under policy: " + validationReport.IsValidUnderPolicy);
            foreach (OfficeIMO.Security.OfficePackageSignaturePartValidationResult signature in validationReport.Signatures) {
                builder.AppendLine("- " + signature.SignaturePart.Uri + ": signature " + signature.CryptographicStatus +
                                   ", certificate chain " + signature.CertificateChainStatus +
                                   ", revocation " + signature.RevocationStatus +
                                   ", timestamp " + signature.TimestampStatus);
            }
            builder.AppendLine("- Save policy: " + savePolicyMessage);
            builder.AppendLine();

            foreach (OfficeIMO.Security.OfficePackageSignaturePartInfo part in signatureInfo.SignatureParts) {
                builder.AppendLine("## " + part.Uri);
                builder.AppendLine();
                builder.AppendLine("- Signature method: " + (part.SignatureMethodAlgorithm ?? string.Empty));
                builder.AppendLine("- Digest methods: " + string.Join(", ", part.SignedReferences
                    .Select(reference => reference.DigestMethodAlgorithm).Where(algorithm => algorithm != null).Distinct()));
                foreach (OfficeIMO.Security.OfficePackageSignatureTimestampInfo timestamp in part.Timestamps) {
                    builder.AppendLine("- Timestamp metadata: " + timestamp.Kind +
                                       " = " + (timestamp.Value ?? string.Empty) +
                                       (string.IsNullOrWhiteSpace(timestamp.Format) ? string.Empty : " (" + timestamp.Format + ")"));
                }

                builder.AppendLine("- X509 subjects: " + string.Join(", ", part.X509SubjectNames));
                foreach (OfficeIMO.Security.OfficePackageSignatureReferenceInfo reference in part.SignedReferences) {
                    builder.AppendLine("- Signed reference: " + (reference.Uri ?? string.Empty) +
                                       " -> " + (reference.TargetPartUri ?? "not a package part") +
                                       " (" + (reference.TargetPartExists?.ToString() ?? "not checked") + ")" +
                                       "; digest: " + reference.DigestVerificationStatus);
                }

                builder.AppendLine();
            }

            if (validationReport.Findings.Count > 0) {
                builder.AppendLine();
                builder.AppendLine("## Validation Findings");
                builder.AppendLine();
                foreach (string finding in validationReport.Findings) {
                    builder.AppendLine("- " + finding);
                }
            }

            File.WriteAllText(path, builder.ToString(), Encoding.UTF8);
        }
    }
}
