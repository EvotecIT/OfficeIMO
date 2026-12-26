namespace OfficeIMO.Email;

/// <summary>Creates the findings of an iCalendar or vCard validation.</summary>
internal static class ContentLineFinding {
    internal static EmailDiagnostic Create(string code, string message, OfficeDiagnosticSeverity severity,
        string? componentName = null, string? propertyName = null) =>
        new EmailDiagnostic(code, message, severity,
            propertyName == null ? componentName : string.Concat(componentName, "/", propertyName), operation: "validate",
            lossKind: OfficeConversionLossKind.None);
}
