using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>The worksheet children that the native XLSB writers encode as BIFF12 records.</summary>
    internal static class XlsbWorksheetContent {
        private const int Spreadsheet = OfficeXmlNamespaces.SpreadsheetML;

        private static readonly HashSet<string> Supported = new(StringComparer.Ordinal) {
            "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
            "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "mergeCells", "conditionalFormatting", "dataValidations",
            "phoneticPr", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter",
            "rowBreaks", "colBreaks", "cellWatches", "ignoredErrors", "legacyDrawing", "legacyDrawingHF", "tableParts", "drawing",
        };

        internal static bool IsSupported(OfficeXmlNode element) =>
            element.NamespaceId == Spreadsheet
            && (Supported.Contains(element.LocalName) || element.LocalName == "extLst" && IsSupportedExtensionList(element));

        private static bool IsSupportedExtensionList(OfficeXmlNode extensionList) {
            foreach (OfficeXmlNode extension in extensionList.Children()) {
                if (!extension.Is(Spreadsheet, "ext")) return false;
                if (Biff12.XlsbFilterControlKind.IsList(extension, Biff12.XlsbFilterControlKind.Worksheet)) continue;
                if (!ExcelSheet.IsDataValidationOnlyExtension(extension) && !extension.Children().ToList().All(static child => child.NamespaceUri == Biff12.XlsbFutureRecord.Excel2010
                    && child.LocalName is XlsbExtendedConditionalFormattingWriter.ElementName or Biff12.XlsbSparklineCodec.ElementName)) return false;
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
        /// <param name="sheet">The worksheet being written.</param>
        /// <param name="externalContent">What to call relationships to something outside the workbook.</param>
        /// <param name="keepsDrawing">Whether the loaded worksheet has a drawing that can stay without notes, for objects such as form controls.</param>
        internal static string? FindUnsupportedPart(ExcelSheet sheet, string externalContent, bool keepsDrawing = false) {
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
                    case ExcelPartKind.ThreadedComments:
                    case ExcelPartKind.Pivot:
                    case ExcelPartKind.Slicers:
                    case ExcelPartKind.Timeline:
                        continue;
                    case ExcelPartKind.VmlDrawing when legacyId != null && relationshipId == legacyId && (hasNotes || keepsDrawing):
                        continue;
                    case ExcelPartKind.VmlDrawing when headerId != null && relationshipId == headerId:
                        continue;
                    default:
                        return "relationship-backed content";
                }
            }
            return worksheet.HasExternalRelationships ? externalContent : null;
        }
    }
}
