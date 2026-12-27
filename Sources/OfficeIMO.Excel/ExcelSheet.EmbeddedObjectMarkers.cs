using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>Counts the embedded OLE objects declared by the worksheet.</summary>
        internal int CountOleObjects() => _excelDocument.ExecuteReadWithoutMaterializing(() => CountOleObjects(ViewWorksheetRoot));

        /// <summary>The pictures of the embedded objects, for outputs that draw the worksheet.</summary>
        internal IReadOnlyList<ExcelObjectPreview> GetObjectPreviews() =>
            _excelDocument.ExecuteReadWithoutMaterializing(() => ExcelObjectPreview.Read(this, ExcelPartRef.WorksheetForMetadata(this)));

        /// <summary>
        /// Counts the form and ActiveX controls of the worksheet. Older workbooks describe their buttons and check boxes
        /// only in the sheet's VML drawing, captions included.
        /// </summary>
        internal int CountFormControls() => _excelDocument.ExecuteReadWithoutMaterializing(() => {
            int declared = CountFormControls(ViewWorksheetRoot);
            return declared > 0 ? declared : CountVmlFormControls();
        });

        private int CountVmlFormControls() {
            XNamespace excel = "urn:schemas-microsoft-com:office:excel";
            int count = 0;
            foreach (ExcelPartRef vml in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.VmlDrawing)) {
                try {
                    // Header and footer pictures live in a VML part too, without client data; notes and pictures are not controls.
                    count += ReadStructuralVml(vml).Descendants(excel + "ClientData")
                        .Count(data => data.Attribute("ObjectType")?.Value is not (null or "Note" or "Pict"));
                } catch (Exception exception) when (exception is XmlException or InvalidDataException) {
                    // A drawing no reader can parse has no control to name.
                }
            }
            return count;
        }

        /// <summary>
        /// Counts the formulas saved without a result, which an export of stored values shows as an empty cell. A formula
        /// whose stored result is empty text has one.
        /// </summary>
        internal int CountFormulasWithoutResult(Func<int, bool>? includesRow = null) =>
            EnumerateFormulaCells().Count(cell => !cell.HasValue && !cell.HasInlineString && (includesRow == null
                || ExcelA1.TryParseCellReferenceFast(cell.Reference, out int row, out _) && includesRow(row)));

        internal static int CountOleObjects(OfficeXmlNode worksheet) => MarkupElements(worksheet, "oleObject").Count();

        internal static int CountFormControls(OfficeXmlNode worksheet) =>
            MarkupElements(worksheet, "control").Count() + MarkupElements(worksheet, "formControl").Count();

        internal static IEnumerable<OfficeXmlNode> MarkupElements(OfficeXmlNode worksheet, string localName) {
            if (worksheet.IsNone) yield break;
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
                    if (string.Equals(child.LocalName, localName, StringComparison.OrdinalIgnoreCase)) yield return child;
                    if (depth < 64) pending.Push((child, depth + 1));
                }
            }
        }
    }
}
