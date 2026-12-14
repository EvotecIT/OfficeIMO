using OfficeIMO.Core.Internal;

namespace OfficeIMO.Word {
    internal static class WordDocumentLoadRouting {
        private static readonly byte[] ZipSignature = { 0x50, 0x4B };
        internal const int SignatureLength = 8;

        internal static bool IsLegacyDoc(byte[] bytes, string? filePath) {
            if (HasZipSignature(bytes)) {
                return false;
            }

            if (OfficeCompoundDocumentDetector.HasCompoundSignature(bytes)) {
                return RouteCompoundDocument(bytes);
            }

            return HasLegacyDocExtension(filePath);
        }

        internal static bool HasLegacyDocExtension(string? filePath) {
            if (string.IsNullOrWhiteSpace(filePath)) return false;
            string extension = Path.GetExtension(filePath);
            return string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".dot", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool HasZipSignature(byte[] bytes) {
            return bytes.Length >= ZipSignature.Length
                && bytes[0] == ZipSignature[0]
                && bytes[1] == ZipSignature[1];
        }

        internal static bool HasOleCompoundSignature(byte[] bytes) {
            return !HasZipSignature(bytes) && OfficeCompoundDocumentDetector.HasCompoundSignature(bytes);
        }

        private static bool RouteCompoundDocument(byte[] bytes) {
            OfficeCompoundDocumentDetector.DocumentKind kind;
            string? error;
            try { kind = OfficeCompoundDocumentDetector.Detect(bytes, out error, preserveResourceLimits: true); }
            catch (OfficeCompoundStreamLimitExceededException exception) {
                throw OfficeInspectionLimit.Exceeded("word", exception.LimitName, exception.MaximumValue, exception);
            }
            switch (kind) {
                case OfficeCompoundDocumentDetector.DocumentKind.WordDocument:
                    return true;
                case OfficeCompoundDocumentDetector.DocumentKind.ExcelWorkbook:
                    throw new InvalidDataException("The input contains a legacy Excel workbook, not a Word document. Load it with OfficeIMO.Excel.ExcelDocument.");
                case OfficeCompoundDocumentDetector.DocumentKind.PowerPointDocument:
                    throw new InvalidDataException("The input contains a legacy PowerPoint presentation, not a Word document. Load it with OfficeIMO.PowerPoint.PowerPointDocument.");
                case OfficeCompoundDocumentDetector.DocumentKind.EncryptedOpenXmlPackage:
                    throw new OfficePasswordException(OfficeLimitOwners.Word, OfficePasswordFailureReason.Required,
                        "The document is encrypted. Set WordLoadOptions.Password to open it.");
                case OfficeCompoundDocumentDetector.DocumentKind.Ambiguous:
                    throw new InvalidDataException("The OLE compound file contains more than one root Office document stream and cannot be routed safely.");
                default:
                    throw new InvalidDataException(string.IsNullOrWhiteSpace(error)
                        ? "The OLE compound file does not contain a recognizable Word document stream."
                        : "The OLE compound file could not be identified safely. " + error);
            }
        }
    }
}
