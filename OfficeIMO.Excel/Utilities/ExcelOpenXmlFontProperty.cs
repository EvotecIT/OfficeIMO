using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

internal static partial class ExcelOpenXmlFontProperty {
    internal static bool IsEnabled(OfficeXmlNode property) =>
        IsEnabled(property.Exists, property.BooleanAttribute("val"));

    private static bool IsEnabled(bool present, bool? value) => present && (value ?? true);

    internal static bool IsUnderlineEnabled(bool present, string? token) => present && token != "none";
}
