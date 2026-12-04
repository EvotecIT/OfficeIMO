using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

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
            int count = 0;
            var pending = new Stack<(OfficeXmlNode Node, int Depth)>();
            pending.Push((worksheet, 0));
            while (pending.Count > 0) {
                (OfficeXmlNode node, int depth) = pending.Pop();
                foreach (OfficeXmlNode child in node.Children()) {
                    // Objects and controls are declared outside the cell grid.
                    if (depth == 0 && child.Is(OfficeXmlNamespaces.SpreadsheetML, "sheetData")) continue;
                    // Excel writes an object in both branches of mc:AlternateContent; count only the branch it reads.
                    if (child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                        OfficeXmlNode branch = GetWorksheetCompatibilityBranch(child);
                        if (branch.Exists && depth < 64) pending.Push((branch, depth + 1));
                        continue;
                    }
                    if (string.Equals(child.LocalName, localName, StringComparison.OrdinalIgnoreCase)) count++;
                    if (depth < 64) pending.Push((child, depth + 1));
                }
            }
            return count;
        }
    }
}
