using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Provenance;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    private const long MaximumProvenanceXmlBytes = 16L * 1024L * 1024L;
    private const string SignatureOriginRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin";
    private const string SignaturePartRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature";
    private const string DocumentRelationship = "http://schemas.microsoft.com/visio/2010/relationships/document";
    private const string ExtendedPropertiesRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
    private const string SignatureOriginContentType = "application/vnd.openxmlformats-package.digital-signature-origin";
    private const string SignaturePartContentType = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml";
    private const string ExtendedPropertiesContentType = "application/vnd.openxmlformats-officedocument.extended-properties+xml";

    /// <summary>Inspects C2PA and IPTC provenance in a saved VSDX package and its supported embedded images.</summary>
    internal static OfficeProvenanceReport InspectProvenance(string filePath, OfficeProvenanceOptions? options = null) =>
        OfficeProvenancePackageMutation.InspectFile(filePath, options, ValidatePackage);

    /// <summary>Validates and inspects encoded VSDX package bytes without accessing the filesystem.</summary>
    internal static OfficeProvenanceReport InspectProvenance(byte[] packageBytes, string fileName = "drawing.vsdx", OfficeProvenanceOptions? options = null) =>
        OfficeProvenancePackageMutation.Inspect(packageBytes, fileName, options, ValidatePackage);

    /// <summary>Removes selected provenance and atomically writes a VSDX package.</summary>
    public static OfficeProvenanceRemovalResult RemoveProvenance(
        string inputPath,
        string outputPath,
        OfficeProvenanceRemovalOptions? options = null) =>
        OfficeProvenancePackageMutation.RemoveFile(inputPath, outputPath, options, StripPackageSignatures, HasPackageSignatures, ValidatePackage);

    /// <summary>Removes selected provenance from encoded VSDX package bytes.</summary>
    public static OfficeProvenanceRemovalResult RemoveProvenance(
        byte[] packageBytes,
        string fileName = "drawing.vsdx",
        OfficeProvenanceRemovalOptions? options = null) =>
        OfficeProvenancePackageMutation.Remove(packageBytes, fileName, options, StripPackageSignatures, HasPackageSignatures, ValidatePackage);

    private static void ValidatePackage(byte[] data, string fileName, OfficeProvenanceOptions options) {
        OfficeProvenanceZip.ValidateForOwningPackageMutation(data, options);
        if (!VisioPackageFormat.TryFromPath(fileName, out VisioPackageType expectedType)) {
            throw new NotSupportedException("The filename extension is not an OfficeIMO-owned Visio Open XML format.");
        }
        using var stream = new MemoryStream(data, writable: false);
        using VisioPackage package = VisioPackage.Open(stream);
        OfficeOpcRelationship[] relationships = package.GetRelationships(null, DocumentRelationship).ToArray();
        if (relationships.Length != 1 || relationships[0].IsExternal) {
            throw new InvalidDataException("The package is not a supported Visio document.");
        }
        string documentName = VisioPackage.GetTargetName(relationships[0]);
        if (!package.PartExists(documentName) || !VisioPackageFormat.TryFromContentType(package.GetPart(documentName).ContentType, out VisioPackageType actualType)) {
            throw new InvalidDataException("The package is not a supported Visio document.");
        }
        if (actualType != expectedType) {
            throw new InvalidDataException($"The Visio package subtype '{actualType}' does not match filename extension '{Path.GetExtension(fileName)}'.");
        }
    }

    private static bool HasPackageSignatures(byte[] data, OfficeProvenanceRemovalOptions options) =>
        OfficeProvenanceZip.HasNativePackageSignature(data, options) ||
        HasRelationshipOwnedApplicationSignatureMetadata(data, options.Limits);

    private static bool HasRelationshipOwnedApplicationSignatureMetadata(byte[] data, OfficeProvenanceOptions limits) {
        using var stream = new MemoryStream(data, writable: false);
        using VisioPackage package = VisioPackage.Open(stream);
        var inspected = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (OfficeOpcRelationship relationship in package.GetRelationships(null, ExtendedPropertiesRelationship)) {
            if (relationship.IsExternal) continue;
            string partName = VisioPackage.GetTargetName(relationship);
            if (!inspected.Add(partName) || !package.PartExists(partName)) continue;
            VisioPackagePart part = package.GetPart(partName);
            if (!string.Equals(part.ContentType, ExtendedPropertiesContentType, StringComparison.OrdinalIgnoreCase)) {
                throw new InvalidDataException("A Visio extended-properties relationship targets a part with an unexpected content type.");
            }
            using Stream input = part.OpenRead();
            byte[] xml = ReadBoundedXml(input, limits);
            // Some writers leave an owned but empty extended-properties part.
            // It carries no DigSig evidence and must not make unrelated native signatures
            // impossible to remove.
            if (xml.Length == 0) continue;
            OfficeProvenanceXml.ValidateMaterializedNodeBudget(xml, limits, "Visio app metadata");
            using var xmlInput = new MemoryStream(xml, writable: false);
            using XmlReader reader = XmlReader.Create(xmlInput, OfficeProvenanceXml.CreateReaderSettings(limits));
            XDocument document = XDocument.Load(reader, LoadOptions.None);
            XNamespace properties = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
            if (document.Root?.Name == properties + "Properties" &&
                document.Root.Elements(properties + "DigSig").Any()) return true;
        }
        return false;
    }

    private static OfficeProvenanceSignatureStripResult StripPackageSignatures(byte[] data, OfficeProvenanceRemovalOptions options) {
        OfficeProvenanceOptions limits = options.Limits;
        long maximumBytes = options.EffectiveMaxIntermediateBytes;
        if (data.LongLength > maximumBytes)
            throw OfficeIMO.Core.Internal.OfficeOutputLimit.Create($"The rewritten asset exceeds the configured output limit of {maximumBytes} bytes.");
        using var input = new MemoryStream(data, writable: false);
        using var output = new OfficeProvenanceBoundedMemoryStream(maximumBytes, data.Length);
        bool hadSignatures = false;
        using (VisioPackage package = VisioPackage.Open(input)) {
            OfficeOpcRelationship[] origins = package.GetRelationships(null, SignatureOriginRelationship).ToArray();
            var signatureParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeOpcRelationship relationship in origins) {
                hadSignatures = true;
                if (relationship.IsExternal) continue;
                string originName = VisioPackage.GetTargetName(relationship);
                if (package.PartExists(originName)) {
                    VisioPackagePart origin = package.GetPart(originName);
                    if (!string.Equals(origin.ContentType, SignatureOriginContentType, StringComparison.OrdinalIgnoreCase)) {
                        throw new InvalidDataException("A Visio signature-origin relationship targets a part with an unexpected content type.");
                    }
                    signatureParts.Add(origin.Name);
                    ValidateRelationshipNodeBudget(package, origin.Name, limits);
                    foreach (OfficeOpcRelationship signature in origin.GetRelationships(SignaturePartRelationship).ToArray()) {
                        if (signature.IsExternal) continue;
                        string signatureName = VisioPackage.GetTargetName(signature);
                        if (!package.PartExists(signatureName)) continue;
                        VisioPackagePart signaturePart = package.GetPart(signatureName);
                        if (!string.Equals(signaturePart.ContentType, SignaturePartContentType, StringComparison.OrdinalIgnoreCase)) {
                            throw new InvalidDataException("A Visio signature relationship targets a part with an unexpected content type.");
                        }
                        signatureParts.Add(signaturePart.Name);
                    }
                }
            }
            foreach (string name in signatureParts) package.DeletePart(name);
            foreach (OfficeOpcRelationship relationship in origins) {
                package.DeleteRelationship(null, relationship.Id);
            }

            var appPropertiesNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(null, ExtendedPropertiesRelationship)) {
                if (relationship.IsExternal) continue;
                appPropertiesNames.Add(VisioPackage.GetTargetName(relationship));
            }
            foreach (string appPropertiesName in appPropertiesNames) {
                if (!package.PartExists(appPropertiesName)) continue;
                VisioPackagePart appProperties = package.GetPart(appPropertiesName);
                if (!string.Equals(appProperties.ContentType, ExtendedPropertiesContentType, StringComparison.OrdinalIgnoreCase)) {
                    throw new InvalidDataException("A Visio extended-properties relationship targets a part with an unexpected content type.");
                }
                XDocument? document = null;
                using (Stream appInput = appProperties.OpenRead()) {
                    byte[] xml = ReadBoundedXml(appInput, limits);
                    if (xml.Length != 0) {
                        OfficeProvenanceXml.ValidateMaterializedNodeBudget(xml, limits, "Visio app metadata");
                        using var xmlInput = new MemoryStream(xml, writable: false);
                        using XmlReader reader = XmlReader.Create(xmlInput, OfficeProvenanceXml.CreateReaderSettings(limits));
                        document = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
                    }
                }
                XNamespace properties = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
                XElement[] digitalSignatures = document?.Root?.Elements(properties + "DigSig").ToArray() ?? Array.Empty<XElement>();
                if (digitalSignatures.Length != 0) {
                    hadSignatures = true;
                    foreach (XElement element in digitalSignatures) element.Remove();
                    using Stream appOutput = appProperties.OpenWrite();
                    document!.Save(appOutput, SaveOptions.DisableFormatting);
                }
            }
            if (!hadSignatures) return new OfficeProvenanceSignatureStripResult(data, hadSignatures: false);
            package.Save(output);
        }
        return new OfficeProvenanceSignatureStripResult(output.ToArray(), hadSignatures: true);
    }

    private static void ValidateRelationshipNodeBudget(VisioPackage package, string sourcePartName, OfficeProvenanceOptions limits) {
        string relationshipPartName = OfficeOpcPartNames.GetRelationshipsPartName(sourcePartName);
        if (!package.PartExists(relationshipPartName)) return;
        using Stream input = package.OpenRead(relationshipPartName);
        byte[] xml = ReadBoundedXml(input, limits);
        OfficeProvenanceXml.ValidateMaterializedNodeBudget(xml, limits, "Visio signature relationships");
    }

    private static byte[] ReadBoundedXml(Stream input, OfficeProvenanceOptions limits) {
        long maximumBytes = Math.Min(limits.MaxAssetBytes, MaximumProvenanceXmlBytes);
        if (input.CanSeek && input.Length > maximumBytes) {
            throw new OfficeLimitExceededException("provenance", "MaxAssetBytes", maximumBytes, message: "Visio app metadata exceeds the configured asset limit.");
        }
        using var output = new MemoryStream();
        byte[] buffer = new byte[81920];
        long total = 0;
        int read;
        while ((read = input.Read(buffer, 0, buffer.Length)) > 0) {
            total += read;
            if (total > maximumBytes) throw new OfficeLimitExceededException("provenance", "MaxAssetBytes", maximumBytes, message: "Visio app metadata exceeds the configured asset limit.");
            output.Write(buffer, 0, read);
        }
        return output.ToArray();
    }

}
