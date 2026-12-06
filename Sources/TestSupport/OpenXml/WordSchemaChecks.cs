using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace OfficeIMO.Word;

/// <summary>Runs independent SDK schema checks over a copy of a document's package, in tests and build verification.</summary>
internal static class WordSchemaChecks {
#if WORD_SCHEMA_CHECKS_OFFICE_ERRORS
    internal static bool IsWordSchemaValid(this WordDocument document) => document.ValidateDocument().Count == 0;

    internal static List<OfficeOpenXmlValidationError> ValidateDocument(this WordDocument document) =>
        Validate(document.CurrentPackageBytes(), ToOfficeValidationError);
#else
    internal static List<ValidationErrorInfo> ValidateDocument(this WordDocument document) =>
        ValidatePackage(document.ToBytes());
#endif

#if WORD_SCHEMA_CHECKS_OFFICE_ERRORS
    private static OfficeOpenXmlValidationError ToOfficeValidationError(ValidationErrorInfo error) =>
        new(error.Id,
            error.ErrorType switch {
                ValidationErrorType.Schema => OfficeOpenXmlValidationErrorType.Schema,
                ValidationErrorType.Semantic => OfficeOpenXmlValidationErrorType.Semantic,
                ValidationErrorType.Package => OfficeOpenXmlValidationErrorType.Package,
                _ => OfficeOpenXmlValidationErrorType.MarkupCompatibility
            },
            error.Description,
            error.Path?.XPath,
            error.Part?.Uri.ToString(),
            error.Node?.LocalName,
            error.RelatedPart?.Uri.ToString(),
            error.RelatedNode?.LocalName);
#endif

    internal static List<ValidationErrorInfo> ValidatePackage(byte[] bytes) => Validate(bytes, error => error);

    // Errors are read while the package is open, since an error's path reads its part.
    private static List<T> Validate<T>(byte[] bytes, Func<ValidationErrorInfo, T> map) {
        using var stream = new MemoryStream(bytes, writable: false);
        using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
        return new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(package).Select(map).ToList();
    }
}
