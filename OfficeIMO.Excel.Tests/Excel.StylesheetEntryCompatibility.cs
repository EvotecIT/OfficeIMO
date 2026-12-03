using System.Text;
using System.Xml.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Style edits on stylesheets spelled differently from the ones OfficeIMO writes.</summary>
public sealed class ExcelStylesheetEntryCompatibilityTests {
    private static readonly XNamespace Spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    [Fact]
    public void Named_style_redefinition_updates_applied_cells_whatever_their_attribute_order() {
        byte[] xlsx;
        using (ExcelDocument document = ExcelDocument.Create()) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Initial").SetFillColor(OfficeColor.Parse("F4CCCC"));
            sheet.DefineNamedStyle("Input", 1, 1);
            sheet.ApplyNamedStyle("Input", "B2:B2");
            xlsx = document.ToBytes();
        }
        // Another producer writes xfId first in the applied format.
        xlsx = RewriteStyles(xlsx, styles => {
            XElement applied = styles.Element(Spreadsheet + "cellXfs")!.Elements(Spreadsheet + "xf")
                .Single(format => (string?)format.Attribute("xfId") == "1");
            XAttribute[] attributes = applied.Attributes().OrderBy(attribute => attribute.Name.LocalName == "xfId" ? 0 : 1).ToArray();
            applied.ReplaceAttributes(attributes);
        });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(xlsx));
        ExcelSheet data = reloaded["Data"];
        data.Cell(1, 3).SetValue("Replacement").SetFillColor(OfficeColor.Parse("C6EFCE"));
        data.DefineNamedStyle("Input", 1, 3);

        Assert.EndsWith("C6EFCE", data.Cell(2, 2).GetStyle().FillPatternForegroundColorArgb, StringComparison.OrdinalIgnoreCase);
    }

    private static byte[] RewriteStyles(byte[] package, Action<XElement> rewrite) =>
        PackageEntries.RewriteXml(package, "xl/styles.xml", rewrite);
}
