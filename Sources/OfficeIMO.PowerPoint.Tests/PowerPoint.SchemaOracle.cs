using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.Tests;

/// <summary>
/// Validates a presentation with the library's structural checks and, independently, with the Open XML SDK schema
/// validator, which these tests keep as a reference for element order and content models.
/// </summary>
internal static class PowerPointSchemaOracle {
    internal static List<OfficeOpenXmlValidationError> ValidateWithSchema(this PowerPointDocument presentation,
        OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
        List<OfficeOpenXmlValidationError> findings = presentation.ValidateDocument(fileFormatVersion).ToList();
        findings.AddRange(ValidateSchema(presentation, fileFormatVersion));
        return findings;
    }

    internal static List<OfficeOpenXmlValidationError> ValidateSchema(PowerPointDocument presentation,
        OfficeOpenXmlFileFormatVersion fileFormatVersion = OfficeOpenXmlFileFormatVersion.Microsoft365) {
        using Stream input = presentation.OpenValidationInput();
        using PresentationDocument package = PresentationDocument.Open(input, false);
        return new OpenXmlValidator(ToSdk(fileFormatVersion)).Validate(package).Select(error =>
            PowerPointPackageValidator.Finding("OpenXmlSdk." + error.Id, error.ErrorType switch {
                ValidationErrorType.Semantic => OfficeOpenXmlValidationErrorType.Semantic,
                ValidationErrorType.Package => OfficeOpenXmlValidationErrorType.Package,
                ValidationErrorType.MarkupCompatibility => OfficeOpenXmlValidationErrorType.MarkupCompatibility,
                _ => OfficeOpenXmlValidationErrorType.Schema
            }, error.Description, error.Part?.Uri.ToString(), error.Path?.XPath)).ToList();
    }

    private static FileFormatVersions ToSdk(OfficeOpenXmlFileFormatVersion version) => version switch {
        OfficeOpenXmlFileFormatVersion.Office2007 => FileFormatVersions.Office2007,
        OfficeOpenXmlFileFormatVersion.Office2010 => FileFormatVersions.Office2010,
        OfficeOpenXmlFileFormatVersion.Office2013 => FileFormatVersions.Office2013,
        OfficeOpenXmlFileFormatVersion.Office2016 => FileFormatVersions.Office2016,
        OfficeOpenXmlFileFormatVersion.Office2019 => FileFormatVersions.Office2019,
        OfficeOpenXmlFileFormatVersion.Office2021 => FileFormatVersions.Office2021,
        _ => FileFormatVersions.Microsoft365
    };
}
