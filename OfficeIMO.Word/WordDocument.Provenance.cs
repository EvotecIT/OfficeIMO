using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Provenance;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word;

public partial class WordDocument {
    /// <summary>Validates and inspects encoded Word package bytes without accessing the filesystem.</summary>
    internal static OfficeProvenanceReport InspectProvenance(byte[] data, string fileName = "document.docx", OfficeProvenanceOptions? options = null) =>
        OfficeProvenancePackageMutation.Inspect(data, fileName, options, ValidatePackage);

    /// <summary>Inspects C2PA and IPTC provenance in a saved Open XML document and its supported embedded images.</summary>
    internal static OfficeProvenanceReport InspectProvenance(string filePath, OfficeProvenanceOptions? options = null) =>
        OfficeProvenancePackageMutation.InspectFile(filePath, options, ValidatePackage);

    /// <summary>Removes selected provenance and atomically writes an Open XML document.</summary>
    public static OfficeProvenanceRemovalResult RemoveProvenance(
        string inputPath,
        string outputPath,
        OfficeProvenanceRemovalOptions? options = null) =>
        OfficeProvenancePackageMutation.RemoveFile(inputPath, outputPath, options, StripPackageSignatures, HasPackageSignatures, ValidatePackage);

    /// <summary>Removes selected provenance from encoded Open XML document bytes.</summary>
    public static OfficeProvenanceRemovalResult RemoveProvenance(
        byte[] documentBytes,
        string fileName = "document.docx",
        OfficeProvenanceRemovalOptions? options = null) =>
        OfficeProvenancePackageMutation.Remove(documentBytes, fileName, options, StripPackageSignatures, HasPackageSignatures, ValidatePackage);

    private static void ValidatePackage(byte[] data, string fileName, OfficeProvenanceOptions options) {
        OfficeProvenanceZip.ValidateForOwningPackageMutation(data, options);
        using var stream = new MemoryStream(data, writable: false);
        using WordprocessingDocument document = WordprocessingDocument.Open(stream, false);
        string expectedExtension = WordFormatCatalog.GetByExtension(fileName).Extension;
        string actualExtension = WordFormatCatalog.GetDescriptor(document.DocumentType).Extension;
        if (!string.Equals(expectedExtension, actualExtension, StringComparison.OrdinalIgnoreCase)) {
            throw new InvalidDataException($"The Word package subtype '{actualExtension}' does not match filename extension '{expectedExtension}'.");
        }
        if (options.RequireStandardOpenXmlDocument && document.DocumentType != DocumentFormat.OpenXml.WordprocessingDocumentType.Document)
            throw new InvalidDataException("The memory-only workflow requires a DOCX document, not a macro-enabled document or template.");
        if (document.MainDocumentPart == null || !IsSupportedMainPartContentType(document.MainDocumentPart.ContentType)) {
            throw new InvalidDataException("The package is not a Word document.");
        }
    }

    private static bool IsSupportedMainPartContentType(string contentType) => new[] {
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        "application/vnd.ms-word.document.macroEnabled.main+xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
        "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"
    }.Contains(contentType, StringComparer.OrdinalIgnoreCase);

    private static bool HasPackageSignatures(byte[] data, OfficeProvenanceRemovalOptions options) =>
        OfficeProvenanceZip.HasNativePackageSignature(data, options) ||
        HasRelationshipOwnedApplicationSignatureMetadata(data, options.Limits);

    private static bool HasRelationshipOwnedApplicationSignatureMetadata(byte[] data, OfficeProvenanceOptions limits) {
        using var stream = new MemoryStream(data, writable: false);
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(stream, leaveOpen: true);
        return WordPackageSignatureMarkup.FindApplicationSignature(package, input => ValidateApplicationProperties(input, limits)).Exists;
    }

    private static OfficeProvenanceSignatureStripResult StripPackageSignatures(byte[] data, OfficeProvenanceRemovalOptions options) {
        long maximumBytes = options.EffectiveMaxIntermediateBytes;
        if (data.LongLength > maximumBytes)
            throw OfficeProvenanceLimitException.CreateOutput($"The rewritten asset exceeds the configured output limit of {maximumBytes} bytes.");
        using var input = new MemoryStream(data, writable: false);
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Open(input, leaveOpen: true);
        if (!WordPackageSignatureMarkup.Remove(package, stream => ValidateApplicationProperties(stream, options.Limits)))
            return new OfficeProvenanceSignatureStripResult(data, hadSignatures: false);
        using var output = new OfficeProvenanceBoundedMemoryStream(maximumBytes, data.Length);
        package.Save(output);
        return new OfficeProvenanceSignatureStripResult(output.ToArray(), hadSignatures: true);
    }

    private static void ValidateApplicationProperties(Stream input, OfficeProvenanceOptions limits) =>
        OfficeProvenanceXml.ValidateMaterializedNodeBudget(input, limits, "Open XML application metadata");
}
