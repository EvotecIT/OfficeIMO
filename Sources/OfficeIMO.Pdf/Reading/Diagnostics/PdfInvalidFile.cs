namespace OfficeIMO.Pdf;

/// <summary>Creates the exception for a structurally defective or unreadable PDF.</summary>
internal static class PdfInvalidFile {
    internal static OfficeInvalidFileException Create(string code, string message, int? objectNumber = null) =>
        new(OfficeLimitOwners.Pdf, message, code: code, item: objectNumber is int number ? $"object {number}" : null);
}
