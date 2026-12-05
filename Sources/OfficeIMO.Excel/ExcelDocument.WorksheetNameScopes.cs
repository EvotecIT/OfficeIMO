using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel;

[PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
public partial class ExcelDocument {
    private void ReindexLocalNamesAfterSheetReorder(IReadOnlyList<object> previous, IReadOnlyList<object> current) {
        var positions = current.Select((sheet, index) => (sheet, index)).ToDictionary(item => item.sheet, item => item.index);
        OfficeXmlNode names = ExcelPartRef.Workbook(this).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames");
        foreach (OfficeXmlNode name in names.Children(OfficeXmlNamespaces.SpreadsheetML, "definedName")) {
            if (name.UInt32Attribute("localSheetId") is uint scope && scope < previous.Count)
                name.SetUInt32Attribute("localSheetId", checked((uint)positions[previous[(int)scope]]));
        }
    }
}
