using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Counts the embedded OLE objects declared by the worksheet.</summary>
        internal int CountOleObjects() => _excelDocument.ExecuteReadWithoutMaterializing(() => CountOleObjects(ViewWorksheetRoot));

        /// <summary>Counts the form and ActiveX control markers declared by the worksheet.</summary>
        internal int CountFormControls() => _excelDocument.ExecuteReadWithoutMaterializing(() => CountFormControls(ViewWorksheetRoot));

        internal static int CountOleObjects(OfficeXmlNode worksheet) => CountMarkupElements(worksheet, "oleObject");

        internal static int CountFormControls(OfficeXmlNode worksheet) =>
            CountMarkupElements(worksheet, "control") + CountMarkupElements(worksheet, "formControl");

        private static int CountMarkupElements(OfficeXmlNode worksheet, string localName) {
            if (worksheet.IsNone) return 0;
            return ExcelWorksheetMarkupScan.SelfAndDescendants(worksheet).Skip(1)
                .Count(element => string.Equals(element.LocalName, localName, StringComparison.OrdinalIgnoreCase));
        }
    }
}
