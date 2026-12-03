using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // CT_TblCellMar and CT_TcMar list w:start before w:left and w:end before w:right.
    [Theory]
    [InlineData("table")]
    [InlineData("cell")]
    public void CellMarginsAreAddedInSchemaOrderNextToStartAndEnd(string scope) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordTableCell cell = table.Rows[0].Cells[0];
        OfficeXmlNode margins = scope == "table"
            ? table.TableNode.GetOrPrependChild(WordXml.W, "tblPr").GetOrAddChild(WordXml.W, "tblCellMar", WordXml.TablePropertiesOrder)
            : cell.CellNode.GetOrPrependChild(WordXml.W, "tcPr").GetOrAddChild(WordXml.W, "tcMar", WordXml.TableCellPropertiesOrder);
        foreach (OfficeXmlNode existing in margins.Elements().ToArray()) existing.Remove();
        foreach (string side in new[] { "start", "end" }) {
            OfficeXmlNode margin = margins.Append(margins.CreateElement(WordXml.W, side));
            margin.SetAttribute(WordXml.W, "w", "100");
            margin.SetAttribute(WordXml.W, "type", "dxa");
        }

        if (scope == "table") {
            table.StyleDetails!.MarginDefaultLeft = OfficeLength.Points(5);
            table.StyleDetails!.MarginDefaultRight = OfficeLength.Points(5);
        } else {
            cell.MarginLeft = OfficeLength.Points(5);
            cell.MarginRight = OfficeLength.Points(5);
        }

        Assert.Equal(new[] { "start", "left", "end", "right" }, margins.Elements().Select(margin => margin.LocalName));
    }
}
