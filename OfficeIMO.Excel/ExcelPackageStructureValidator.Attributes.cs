using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelPackageStructureValidator {
        private void ValidateWorksheetPrintSettings(OfficeXmlNode worksheet, string partName) {
            foreach (OfficeXmlNode setup in worksheet.Children(Spreadsheet, "pageSetup")) {
                foreach (OfficeXmlAttribute attribute in setup.Attributes()) {
                    if (attribute.NamespaceUri.Length != 0) continue;
                    string? expected = attribute.LocalName switch {
                        "horizontalDpi" or "verticalDpi" when !TryReadUnsigned(attribute.Value, out uint dpi) || dpi == 0
                            => "a positive unsigned integer",
                        "paperSize" or "firstPageNumber" or "fitToWidth" or "fitToHeight" or "copies" or "scale"
                            when !TryReadUnsigned(attribute.Value, out _) => "an unsigned integer",
                        "useFirstPageNumber" or "usePrinterDefaults" or "blackAndWhite" or "draft"
                            when OfficeXmlViewValues.ParseBoolean(attribute.Value) == null => "a Boolean",
                        "orientation" when attribute.Value is not ("default" or "portrait" or "landscape")
                            => "default, portrait, or landscape",
                        "pageOrder" when attribute.Value is not ("downThenOver" or "overThenDown")
                            => "downThenOver or overThenDown",
                        _ => null
                    };
                    if (expected != null)
                        Report("page-setup-attribute", partName, "/worksheet/pageSetup",
                            $"The pageSetup attribute '{attribute.LocalName}' has invalid value '{attribute.Value}'. Expected {expected}.");
                }
            }
        }

        private void ValidateConditionalFormatColors(OfficeXmlNode worksheet, string partName) {
            foreach (OfficeXmlNode format in worksheet.Children(Spreadsheet, "conditionalFormatting")) {
                foreach (OfficeXmlNode rule in format.Children(Spreadsheet, "cfRule")) {
                    foreach (OfficeXmlNode color in rule.Child(Spreadsheet, "colorScale").Children(Spreadsheet, "color")) {
                        if (color.Attribute("rgb") is string rgb && (rgb.Length != 8 || !rgb.All(Uri.IsHexDigit)))
                            Report("conditional-format-color", partName, "/worksheet/conditionalFormatting/cfRule/colorScale/color",
                                $"The color attribute 'rgb' has invalid value '{rgb}'. Expected eight hexadecimal ARGB digits.");
                    }
                }
            }
        }

        private void ValidateTableStyle(OfficeXmlNode table, string partName) {
            if (table.Is(Spreadsheet, "table") && table.Child(Spreadsheet, "tableStyleInfo").Attribute("name") == string.Empty)
                Report("table-style-name", partName, "/table/tableStyleInfo",
                    "The tableStyleInfo attribute 'name' must contain at least one character when present.");
        }
    }
}
