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
            cell.PaddingLeft = OfficeLength.Points(5);
            cell.PaddingRight = OfficeLength.Points(5);
        }

        Assert.Equal(new[] { "start", "left", "end", "right" }, margins.Elements().Select(margin => margin.LocalName));
    }

    [Fact]
    public void CellPropertiesKeepHeadersBeforeCellRevisionMarks() {
        using WordDocument document = WordDocument.Create();
        WordTableCell cell = document.AddTable(1, 1, WordTableStyle.TableGrid).Rows[0].Cells[0];
        OfficeXmlNode properties = cell.CellNode.GetOrPrependChild(WordXml.W, "tcPr");
        properties.Append(properties.CreateElement(WordXml.W, "headers"));
        OfficeXmlNode inserted = properties.Append(properties.CreateElement(WordXml.W, "cellIns"));
        inserted.SetAttribute(WordXml.W, "id", "1");
        inserted.SetAttribute(WordXml.W, "author", "Reviewer");

        cell.PaddingTop = OfficeLength.Points(5);

        List<string> names = properties.Elements().Select(child => child.LocalName).ToList();
        Assert.True(names.IndexOf("headers") < names.IndexOf("cellIns"), string.Join(", ", names));
    }
}
