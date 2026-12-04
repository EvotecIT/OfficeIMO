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

        private void ValidateFontChildren(OfficeXmlNode stylesheet, string partName) {
            int index = 0;
            foreach (OfficeXmlNode font in stylesheet.Child(Spreadsheet, "fonts").Children(Spreadsheet, "font")) {
                _cancellationToken.ThrowIfCancellationRequested();
                if (Full) return;
                index++;
                int previous = 0;
                foreach (OfficeXmlNode child in font.Children()) {
                    if (child.NamespaceId != Spreadsheet) continue;
                    int order = child.LocalName switch {
                        "sz" => 1,
                        "color" => 2,
                        "name" => 3,
                        "family" => 4,
                        "charset" => 5,
                        "scheme" => 6,
                        _ => 0
                    };
                    if (order == 0) continue;
                    if (order < previous) {
                        Report("font-child-order", partName,
                            "/styleSheet/fonts/font[" + InvariantNumberText.Get(index) + "]",
                            $"Unexpected font child '{child.LocalName}' in this position.");
                        break;
                    }
                    previous = order;
                }
            }
        }

        private void ValidateTable(OfficeXmlNode table, string partName) {
            if (!table.Is(Spreadsheet, "table")) {
                Report("table-root", partName, null, "The table part has no SpreadsheetML table root.");
                return;
            }

            OfficeXmlNode columns = table.Child(Spreadsheet, "tableColumns");
            if (!columns.Child(Spreadsheet, "tableColumn").Exists || columns.NextSiblingNamed(Spreadsheet, "tableColumns").Exists)
                Report("table-columns", partName, "/table/tableColumns",
                    "A table must contain one tableColumns element with at least one tableColumn.");

            if (table.Child(Spreadsheet, "tableStyleInfo").Attribute("name") is { } name
                && name.Length is < 1 or > 255)
                Report("table-style-name", partName, "/table/tableStyleInfo",
                    "The tableStyleInfo attribute 'name' must contain 1 through 255 characters when present.");
        }
    }
}
