using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
#if WORD_LIVE_SCHEMA_CHECKS
using OfficeIMO.OpenXml.Internal;
#endif

namespace OfficeIMO.Word;

/// <summary>Runs independent SDK schema checks in tests and build verification.</summary>
internal static class WordSchemaChecks {
#if WORD_LIVE_SCHEMA_CHECKS
    internal static bool IsWordSchemaValid(this WordDocument document) => document.ValidateDocument().Count == 0;

    internal static List<OfficeOpenXmlValidationError> ValidateDocument(this WordDocument document) =>
        new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document._wordprocessingDocument)
            .Select(error => error.ToOfficeValidationError()).ToList();
#else
    internal static List<ValidationErrorInfo> ValidateDocument(this WordDocument document) =>
        ValidatePackage(document.ToBytes());

    internal static List<ValidationErrorInfo> ValidatePackage(byte[] bytes) {
        using var stream = new MemoryStream(bytes, writable: false);
        using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
        return new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(package).ToList();
    }
#endif
}
