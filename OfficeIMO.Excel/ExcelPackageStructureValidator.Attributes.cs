using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelPackageStructureValidator {
        private void ValidateWorksheetPrintSettings(OfficeXmlNode worksheet, string partName) {
            ValidatePageSetup(worksheet, partName, "/worksheet");
            foreach (OfficeXmlNode view in worksheet.Child(Spreadsheet, "customSheetViews").Children(Spreadsheet, "customSheetView"))
                ValidatePageSetup(view, partName, "/worksheet/customSheetViews/customSheetView");
        }

        private void ValidatePageSetup(OfficeXmlNode parent, string partName, string parentPath) {
            foreach (OfficeXmlNode setup in parent.Children(Spreadsheet, "pageSetup")) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (Full) return;
                foreach (OfficeXmlAttribute attribute in setup.Attributes()) {
                    if (attribute.NamespaceUri.Length != 0) continue;
                    string? expected = attribute.LocalName switch {
                        "horizontalDpi" or "verticalDpi" when !TryReadUnsigned(attribute.Value, out uint dpi) || dpi == 0
                            => "a positive unsigned integer",
                        "fitToWidth" or "fitToHeight" when !TryReadUnsigned(attribute.Value, out uint pages) || pages > 32767
                            => "an unsigned integer from 0 through 32767",
                        "copies" when !TryReadUnsigned(attribute.Value, out uint copies) || copies is < 1 or > 32767
                            => "an unsigned integer from 1 through 32767",
                        "paperSize" or "firstPageNumber" or "scale" when !TryReadUnsigned(attribute.Value, out _)
                            => "an unsigned integer",
                        "useFirstPageNumber" or "usePrinterDefaults" or "blackAndWhite" or "draft"
                            when OfficeXmlViewValues.ParseBoolean(attribute.Value) == null => "a Boolean",
                        "orientation" when attribute.Value is not ("default" or "portrait" or "landscape")
                            => "default, portrait, or landscape",
                        "pageOrder" when attribute.Value is not ("downThenOver" or "overThenDown")
                            => "downThenOver or overThenDown",
                        _ => null
                    };
                    if (expected != null)
                        Report("page-setup-attribute", partName, parentPath + "/pageSetup",
                            $"The pageSetup attribute '{attribute.LocalName}' has invalid value '{attribute.Value}'. Expected {expected}.");
                }
            }
        }

        private void ValidateConditionalFormatColors(OfficeXmlNode worksheet, string partName) {
            foreach (OfficeXmlNode format in worksheet.Children(Spreadsheet, "conditionalFormatting")) {
                foreach (OfficeXmlNode rule in format.Children(Spreadsheet, "cfRule")) {
                    _cancellationToken.ThrowIfCancellationRequested();
                    if (Full) return;
                    foreach (OfficeXmlNode setting in rule.Children()) {
                        if (setting.NamespaceId != Spreadsheet || setting.LocalName is not ("colorScale" or "dataBar")) continue;
                        foreach (OfficeXmlNode color in setting.Children(Spreadsheet, "color")) {
                            if (color.Attribute("rgb") is string rgb && (rgb.Length != 8 || !rgb.All(Uri.IsHexDigit)))
                                Report("conditional-format-color", partName, "/worksheet/conditionalFormatting/cfRule/" + setting.LocalName + "/color",
                                    $"The color attribute 'rgb' has invalid value '{rgb}'. Expected eight hexadecimal ARGB digits.");
                        }
                    }
                }
            }
        }

        private void ValidateTableStyle(OfficeXmlNode table, string partName) {
            if (table.Is(Spreadsheet, "table") && table.Child(Spreadsheet, "tableStyleInfo").Attribute("name") is { } name
                && name.Length is < 1 or > 255)
                Report("table-style-name", partName, "/table/tableStyleInfo",
                    "The tableStyleInfo attribute 'name' must contain 1 through 255 characters when present.");
        }
    }
}
