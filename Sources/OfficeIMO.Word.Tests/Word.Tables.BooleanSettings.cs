using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(null, true)]
    [InlineData("on", true)]
    [InlineData("off", false)]
    public void TableCellBooleanGettersHonorExplicitValuesAcrossFormats(string? value, bool enabled) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordTableCell cell = table.Rows[0].Cells[0];
        cell.Edit(c => {
            W.TableCellProperties properties = c.GetFirstChild<W.TableCellProperties>()!;
            properties.AddChild(WithValue(new W.NoWrap(), value), true);
            properties.AddChild(WithValue(new W.TableCellFitText(), value), true);
            properties.AddChild(WithValue(new W.HideMark(), value), true);
        });
        Assert.Equal(!enabled, cell.WrapText);
        Assert.Equal(enabled, cell.FitText);
        Assert.Equal(enabled, cell.HideMark);
        Assert.Empty(document.ValidateDocument());
        foreach (WordFileFormat format in new[] { WordFileFormat.Docx, WordFileFormat.Doc }) {
            using WordDocument restored = WordDocument.Load(new MemoryStream(document.ToBytes(format)));
            WordTableCell read = restored.Tables[0].Rows[0].Cells[0];
            Assert.Equal(!enabled, read.WrapText);
            Assert.Equal(enabled, read.FitText);
            Assert.Equal(enabled, read.HideMark);
        }
    }

    [Theory]
    [InlineData("wrap")]
    [InlineData("rowBreak")]
    [InlineData("header")]
    public void TableBooleanSettersOverrideAnExistingExplicitOffValue(string setting) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordTableRow row = table.Rows[0];
        WordTableCell cell = row.Cells[0];
        if (setting == "wrap") {
            cell.Edit(c => c.GetFirstChild<W.TableCellProperties>()!.AddChild(WithValue(new W.NoWrap(), "off"), true));
            cell.WrapText = false;
        } else {
            var rowProperties = row.AddTableRowProperties();
            if (setting == "header") {
                rowProperties.Append(WordNodeXml.Node(WithValue(new W.TableHeader(), "off")));
                row.RepeatHeaderRowAtTheTopOfEachPage = true;
            } else {
                rowProperties.Append(WordNodeXml.Node(WithValue(new W.CantSplit(), "off")));
                row.AllowRowToBreakAcrossPages = false;
            }
        }
        Assert.Equal(setting == "header", ReadTableBoolean(table, setting));
        Assert.Empty(document.ValidateDocument());
        foreach (WordFileFormat format in new[] { WordFileFormat.Docx, WordFileFormat.Doc }) {
            using WordDocument restored = WordDocument.Load(new MemoryStream(document.ToBytes(format)));
            Assert.Equal(setting == "header", ReadTableBoolean(restored.Tables[0], setting));
        }
    }

    [Theory]
    [InlineData("header")]
    [InlineData("rowBreak")]
    public void TableRowFlagsIgnoreAValueThatIsNotOnOff(string setting) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordTableRow row = table.Rows[0];
        OfficeXmlNode properties = row.AddTableRowProperties();
        OfficeXmlNode flag = properties.Append(properties.CreateElement(OfficeIMO.Word.OpenXml.WordXml.W, setting == "header" ? "tblHeader" : "cantSplit"));
        flag.SetAttribute(OfficeIMO.Word.OpenXml.WordXml.W, "val", "yes");

        Assert.Equal(setting == "rowBreak", ReadTableBoolean(table, setting));
    }

    private static T WithValue<T>(T element, string? value) where T : OpenXmlElement {
        if (value != null) element.SetAttribute(new OpenXmlAttribute("w", "val", "http://schemas.openxmlformats.org/wordprocessingml/2006/main", value));
        return element;
    }

    private static bool ReadTableBoolean(WordTable table, string setting) => setting switch {
        "wrap" => table.Rows[0].Cells[0].WrapText,
        "header" => table.Rows[0].RepeatHeaderRowAtTheTopOfEachPage,
        "rowBreak" => table.Rows[0].AllowRowToBreakAcrossPages,
        _ => throw new ArgumentOutOfRangeException(nameof(setting))
    };
}
