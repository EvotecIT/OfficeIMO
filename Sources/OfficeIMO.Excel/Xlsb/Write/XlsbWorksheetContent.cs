using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>The worksheet children that the native XLSB writers encode as BIFF12 records.</summary>
    internal static class XlsbWorksheetContent {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        private static readonly HashSet<string> Supported = new(StringComparer.Ordinal) {
            "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
            "sheetProtection", "autoFilter", "sortState", "mergeCells", "conditionalFormatting", "dataValidations",
            "phoneticPr", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter",
            "rowBreaks", "colBreaks", "ignoredErrors", "legacyDrawing", "legacyDrawingHF", "tableParts", "drawing",
        };

        // An extension list holding only Office 2010 validation rules is written with the ordinary validation records.
        internal static bool IsSupported(OfficeXmlNode element) =>
            element.NamespaceId == Spreadsheet
            && (Supported.Contains(element.LocalName) || element.LocalName == "extLst" && IsValidationOnlyExtensionList(element));

        private static bool IsValidationOnlyExtensionList(OfficeXmlNode extensionList) {
            foreach (OfficeXmlNode extension in extensionList.Children()) {
                if (!extension.Is(Spreadsheet, "ext") || !ExcelSheet.IsDataValidationOnlyExtension(extension)) return false;
            }
            return true;
        }

        // Only conditionalFormatting may occur more than once among the supported children.
        internal static bool IsRepeatable(OfficeXmlNode element) => element.Is(Spreadsheet, "conditionalFormatting");

        internal static string? FindUnsupported(ExcelSheet sheet) => FindUnsupported(sheet.WorksheetMetadataRoot);

        internal static string? FindUnsupported(OfficeXmlNode worksheet) {
            if (ExcelDocument.HasMiscellaneousPartChildren(worksheet)) return "worksheet comments or processing instructions";
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (!IsSupported(child)) return child.LocalName;
            }
            return null;
        }

        /// <summary>Every kind of worksheet content the native writers can't encode, each named once.</summary>
        internal static IEnumerable<string> FindAllUnsupported(OfficeXmlNode worksheet) {
            var seen = new HashSet<string>(StringComparer.Ordinal);
            if (ExcelDocument.HasMiscellaneousPartChildren(worksheet)) yield return "worksheet comments or processing instructions";
            foreach (OfficeXmlNode child in worksheet.Children()) {
                if (!IsSupported(child) && seen.Add(child.LocalName)) yield return child.LocalName;
            }
        }

        /// <summary>Returns the first worksheet relationship the native writers cannot carry.</summary>
        internal static string? FindUnsupportedPart(ExcelSheet sheet, string externalContent) {
            ExcelPartRef worksheet = ExcelPartRef.WorksheetForMetadata(sheet);
            string? legacyId = sheet.WorksheetMetadataRoot.Child(Spreadsheet, "legacyDrawing")
                .Attribute(OfficeXmlNamespaces.Relationships, "id");
            string? headerId = sheet.WorksheetMetadataRoot.Child(Spreadsheet, XlsbWorksheetHeaderPictures.ElementName)
                .Attribute(OfficeXmlNamespaces.Relationships, "id");
            bool hasNotes = worksheet.FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists;
            foreach (var (relationshipId, part) in worksheet.Parts) {
                switch (part.Kind) {
                    case ExcelPartKind.WorksheetComments:
                    case ExcelPartKind.Table:
                    case ExcelPartKind.Drawings:
                    case ExcelPartKind.PrinterSettings:
                        continue;
                    case ExcelPartKind.VmlDrawing when legacyId != null && relationshipId == legacyId && hasNotes:
                        continue;
                    case ExcelPartKind.VmlDrawing when headerId != null && relationshipId == headerId:
                        continue;
                    case ExcelPartKind.ThreadedComments:
                        return "threaded comments; legacy notes (SetComment) are supported";
                    default:
                        return "relationship-backed content";
                }
            }
            return worksheet.HasExternalRelationships ? externalContent : null;
        }
    }
}
