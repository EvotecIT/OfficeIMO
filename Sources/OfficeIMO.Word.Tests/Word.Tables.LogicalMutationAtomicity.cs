using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class WordLogicalTableMutationAtomicityTests {
    [Fact]
    public void RectangularMergeRejectsExcessiveCellDepthBeforeChangingEarlierRows() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 2);
        table.Rows[0].Cells[0].Paragraphs[0].Text = "ANCHOR";
        table.Rows[0].Cells[1].Paragraphs[0].Text = "NEIGHBOR";
        WrapBeyondLimit(table.Rows[1].Cells[1].CellNode);
        string before = table.Xml().OuterXml;

        Assert.Throws<InvalidDataException>(() => table.MergeCells(0, 0, 2, 2, keepContent: true));

        Assert.Equal(before, table.Xml().OuterXml);
    }

    [Fact]
    public void InsertionRejectsExcessiveRowDepthBeforeAppending() {
        using WordDocument document = WordDocument.Create();
        var table = document.AddTable(2, 1);
        WrapBeyondLimit(table!.Rows[1].RowNode);
        string before = table.Xml().OuterXml;

        Assert.Throws<InvalidDataException>(() => table.AddRow(0, new object?[] { "NEW" }));

        Assert.Equal(before, table.Xml().OuterXml);
    }

    [Theory]
    [InlineData("horizontal", false)]
    [InlineData("horizontal", true)]
    [InlineData("vertical-cell", false)]
    [InlineData("vertical-cell", true)]
    [InlineData("vertical-row", false)]
    [InlineData("vertical-row", true)]
    public void ExcessiveLogicalContainerDepthRejectsBeforeChangingMergeStateOrContent(string direction, bool split) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(3, 3);
        WordTableCell anchor = table.Rows[0].Cells[0];
        WordTableCell first = direction == "horizontal" ? table.Rows[0].Cells[1] : table.Rows[1].Cells[0];
        WordTableCell last = direction == "horizontal" ? table.Rows[0].Cells[2] : table.Rows[2].Cells[0];
        anchor.Paragraphs[0].Text = "ANCHOR";
        first.Paragraphs[0].Text = "FIRST";
        last.Paragraphs[0].Text = "LAST";
        if (split) {
            if (direction == "horizontal") {
                anchor.HorizontalMerge = WordCellMerge.Restart;
                first.HorizontalMerge = last.HorizontalMerge = WordCellMerge.Continue;
            } else {
                anchor.VerticalMerge = WordCellMerge.Restart;
                first.VerticalMerge = last.VerticalMerge = WordCellMerge.Continue;
            }
        }
        OfficeXmlNode target = direction == "vertical-row" ? table.Rows[2].RowNode : last.CellNode;
        WrapBeyondLimit(target);
        string before = table.Xml().OuterXml;

        Assert.Throws<InvalidDataException>(() => {
            if (direction == "horizontal") {
                if (split) anchor.SplitHorizontally(2);
                else anchor.MergeHorizontally(2, copyParagraphs: true);
            } else {
                if (split) anchor.SplitVertically(2);
                else anchor.MergeVertically(2, copyParagraphs: true);
            }
        });

        Assert.Equal(before, table.Xml().OuterXml);
    }

    private static void WrapBeyondLimit(OfficeXmlNode target) {
        for (int depth = 0; depth < 129; depth++) {
            OfficeXmlNode parent = target.Parent;
            OfficeXmlNode wrapper = parent.InsertBefore(parent.CreateElement(WordXml.W, "customXml"), target);
            target.Remove();
            wrapper.Append(target);
            target = wrapper;
        }
    }
}
