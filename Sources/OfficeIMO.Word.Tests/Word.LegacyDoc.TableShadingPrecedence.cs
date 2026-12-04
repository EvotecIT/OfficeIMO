using OfficeIMO.Word;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData("child")]
    [InlineData("grandchild")]
    [InlineData("direct")]
    [InlineData("conditional")]
    [InlineData("conditional-child")]
    public void LegacyDoc_TableShading_AutomaticCellClearsStopLowerPriorityFill(string kind) {
        using WordDocument source = WordDocument.Create();
        bool child = kind is "child" or "grandchild" or "conditional-child";
        WordTable table = CreateTableShadingPrecedenceFixture(source, child);
        table.StyleDetails!.ShadingFillValue = "auto";
        table.StyleDetails.CellSpacing = global::OfficeIMO.OfficeLength.Points(6);
        W.Style Own(W.Styles styles) => styles.Elements<W.Style>().Single(s => s.StyleId?.Value == (child ? "ShadingChild" : "TableGrid"));
        if (kind is "child" or "grandchild") {
            WordPartXml.EditStyles(source, styles => {
                Own(styles).AddChild(new W.StyleTableCellProperties(new W.Shading {
                    Val = W.ShadingPatternValues.Clear, Fill = "auto" }), true);
                if (kind == "grandchild") {
                    styles.Append(new W.Style(new W.StyleName { Val = "Shading grandchild" }, new W.BasedOn { Val = "ShadingChild" }) {
                        Type = W.StyleValues.Table, StyleId = "ShadingGrandchild", CustomStyle = true
                    });
                }
            });
            if (kind == "grandchild") SetLastTableStyleId(source, "ShadingGrandchild");
        } else if (kind == "direct") {
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.ShadingFillValue = "auto";
            cell.ShadingFillValue = cell.ShadingFillValue;
        }
        else {
            WordPartXml.EditStyles(source, styles => {
                W.Style grid = styles.Elements<W.Style>().Single(s => s.StyleId?.Value == "TableGrid");
                if (kind == "conditional-child") grid.Append(new W.TableStyleProperties(
                    new W.TableStyleConditionalFormattingTableCellProperties(new W.Shading {
                        Val = W.ShadingPatternValues.Clear, Fill = "00FF00" })) { Type = W.TableStyleOverrideValues.FirstRow });
                Own(styles).Append(new W.TableStyleProperties(new W.TableStyleConditionalFormattingTableCellProperties(
                    new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = "auto" })) { Type = W.TableStyleOverrideValues.FirstRow });
            });
        }
        Assert.Empty(source.ValidateDocument());
        using WordDocument restored = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        for (int row = 0; row < 2; row++) for (int column = 0; column < 2; column++) {
            bool cleared = kind is "child" or "grandchild" || (row == 0 && (kind != "direct" || column == 0));
            Assert.Equal(cleared ? null : OfficeColor.Parse("FFFF00"), restored.Tables[0].Rows[row].Cells[column].ShadingFillColor);
        }
        Assert.Empty(restored.ValidateDocument());
    }

    [Theory]
    [InlineData("auto", false)]
    [InlineData("auto", true)]
    [InlineData("foreground", false)]
    [InlineData("foreground", true)]
    [InlineData("red", false)]
    [InlineData("red", true)]
    public void LegacyDoc_TableShading_CellDefaultsSurviveDirectTableGapFormatting(string direct, bool inherited) {
        using WordDocument source = WordDocument.Create();
        WordTable table = CreateTableShadingPrecedenceFixture(source, inherited);
        if (direct == "foreground") table.StyleDetails!.ShadingColor = OfficeColor.Parse("FF0000");
        else table.StyleDetails!.ShadingFillValue = direct == "auto" ? "auto" : "FF0000";
        table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points((direct == "red" ? (short)0 : (short)120) / 20D);
        using WordDocument restored = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.All(restored.Tables[0].Rows.SelectMany(row => row.Cells), cell => Assert.Equal(OfficeColor.Parse("FFFF00"), cell.ShadingFillColor));
        Assert.Equal(global::OfficeIMO.OfficeLength.Points((direct == "red" ? (short)0 : (short)120) / 20D), restored.Tables[0].StyleDetails!.CellSpacing);
        Assert.Empty(restored.ValidateDocument());
    }

    [Fact]
    public void LegacyDoc_TableShading_ZeroSpacingDoesNotPromoteTableFillIntoCells() {
        using WordDocument source = WordDocument.Create();
        WordTable table = source.AddTable(1, 1, WordTableStyle.TableGrid);
        table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points(0);
        table.StyleDetails.ShadingFillColor = OfficeColor.Parse("FF0000");
        using WordDocument restored = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Null(restored.Tables[0].Rows[0].Cells[0].ShadingFillColor);
    }

    [Fact]
    public void LegacyDoc_TableShading_DirectAndConditionalCellColorsRetainPriority() {
        using WordDocument source = WordDocument.Create();
        WordTable table = CreateTableShadingPrecedenceFixture(source, false);
        table.StyleDetails!.CellSpacing = global::OfficeIMO.OfficeLength.Points(6);
        table.StyleDetails.ShadingFillValue = "auto";
        table.Rows[0].Cells[0].ShadingFillColor = OfficeColor.Parse("FFFFFF");
        WordPartXml.EditStyles(source, styles => styles.Elements<W.Style>().Single(s => s.StyleId?.Value == "TableGrid")
            .Append(new W.TableStyleProperties(new W.TableStyleConditionalFormattingTableCellProperties(
                new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = "00FF00" })) { Type = W.TableStyleOverrideValues.FirstRow }));
        using WordDocument restored = WordDocument.Load(new MemoryStream(source.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Equal(OfficeColor.Parse("FFFFFF"), restored.Tables[0].Rows[0].Cells[0].ShadingFillColor);
        Assert.Equal(OfficeColor.Parse("00FF00"), restored.Tables[0].Rows[0].Cells[1].ShadingFillColor);
        Assert.All(restored.Tables[0].Rows[1].Cells, cell => Assert.Equal(OfficeColor.Parse("FFFF00"), cell.ShadingFillColor));
    }

    private static WordTable CreateTableShadingPrecedenceFixture(WordDocument document, bool inherited) {
        WordTable table = document.AddTable(2, 2, WordTableStyle.TableGrid);
        WordPartXml.EditStyles(document, styles => {
            W.Style grid = styles.Elements<W.Style>().Single(s => s.StyleId?.Value == "TableGrid");
            grid.GetFirstChild<W.StyleTableProperties>()!.AddChild(new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = "0000FF" }, true);
            var cellProperties = grid.GetFirstChild<W.StyleTableCellProperties>();
            if (cellProperties == null) { cellProperties = new W.StyleTableCellProperties(); grid.AddChild(cellProperties, true); }
            cellProperties.AddChild(new W.Shading { Val = W.ShadingPatternValues.Clear, Fill = "FFFF00" }, true);
            if (inherited) {
                styles.Append(new W.Style(new W.StyleName { Val = "Shading child" }, new W.BasedOn { Val = "TableGrid" }) {
                    Type = W.StyleValues.Table, StyleId = "ShadingChild", CustomStyle = true
                });
            }
        });
        if (inherited) SetLastTableStyleId(document, "ShadingChild");
        return table;
    }

    // Sets w:tblStyle in the body markup, so the document stays on its own package for the style edits that follow.
    private static void SetLastTableStyleId(WordDocument document, string styleId) =>
        WordPartXml.EditBody(document, body => body.Elements<W.Table>().Last().TableProperties!.TableStyle = new W.TableStyle { Val = styleId });
}
