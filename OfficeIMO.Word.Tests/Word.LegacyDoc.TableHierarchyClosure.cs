using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void LegacyDoc_TableHierarchy_ConditionalInheritanceAndRegionPrecedence(bool derived, bool direct) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 1, WordTableStyle.TableGrid);
        WordPartXml.EditStyles(document, styles => {
            Style grid = styles.Elements<Style>().Single(s => s.StyleId?.Value == "TableGrid");
            grid.StyleParagraphProperties = new StyleParagraphProperties(new SpacingBetweenLines { After = "80" });
            grid.StyleRunProperties = new StyleRunProperties(new Color { Val = "00FF00" });
            grid.Append(new TableStyleProperties(new StyleParagraphProperties(new SpacingBetweenLines { After = "999" }),
                new StyleRunProperties(new Color { Val = "333333" })) { Type = TableStyleOverrideValues.WholeTable });
            grid.Append(new TableStyleProperties(new StyleParagraphProperties(new SpacingBetweenLines { After = "240" }),
                new StyleRunProperties(new Color { Val = "FF0000" })) { Type = TableStyleOverrideValues.FirstRow });
            if (derived) {
                styles.Append(new Style(new StyleName { Val = "Derived Conditional Grid" }, new BasedOn { Val = "TableGrid" },
                    new TableStyleProperties(new StyleParagraphProperties(new SpacingBetweenLines { After = "360" }),
                        new StyleRunProperties(new Color { Val = "0000FF" })) { Type = TableStyleOverrideValues.FirstRow }) {
                    Type = StyleValues.Table, StyleId = "DerivedConditionalGrid", CustomStyle = true
                });
            }
        });
        table.Edit(t => {
            if (derived) t.TableProperties!.TableStyle = new TableStyle { Val = "DerivedConditionalGrid" };
            t.TableProperties!.TableLook = new TableLook { FirstRow = true, NoHorizontalBand = true, NoVerticalBand = true };
        });
        WordParagraph header = table.Rows[0].Cells[0].Paragraphs[0];
        header.Text = "Header";
        if (direct) { header.Color = OfficeColor.Parse("FF00FF"); header.LineSpacingAfter = global::OfficeIMO.OfficeLength.Points(3D); }
        table.Rows[1].Cells[0].Paragraphs[0].Text = "Body";
        using WordDocument restored = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        WordTable result = Assert.Single(restored.Tables);
        Assert.Equal(OfficeColor.Parse(direct ? "FF00FF" : derived ? "0000FF" : "FF0000"), result.Rows[0].Cells[0].Paragraphs[0].Color);
        Assert.Equal(direct ? 60 : derived ? 360 : 240, checked((int?)(result.Rows[0].Cells[0].Paragraphs[0].LineSpacingAfter?.ToTwips())));
        Assert.Equal(OfficeColor.Parse("00FF00"), result.Rows[1].Cells[0].Paragraphs[0].Color);
        Assert.Equal(80, checked((int?)(result.Rows[1].Cells[0].Paragraphs[0].LineSpacingAfter?.ToTwips())));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void LegacyDoc_TableHierarchy_ParagraphRunStylePrecedesTableRunDefaults(bool inheritedParagraph, bool direct) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableGrid);
        WordPartXml.EditStyles(document, styles => {
            styles.Elements<Style>().Single(s => s.StyleId?.Value == "TableGrid").StyleRunProperties =
                new StyleRunProperties(new Color { Val = "FF0000" });
            styles.Append(new Style(new StyleName { Val = "Cell Blue" }, new BasedOn { Val = "Normal" },
                new StyleRunProperties(new Color { Val = "0000FF" })) {
                Type = StyleValues.Paragraph, StyleId = "CellBlue", CustomStyle = true
            });
            if (inheritedParagraph) {
                styles.Append(new Style(new StyleName { Val = "Derived Cell Blue" }, new BasedOn { Val = "CellBlue" }) {
                    Type = StyleValues.Paragraph, StyleId = "DerivedCellBlue", CustomStyle = true
                });
            }
        });
        WordParagraph paragraph = table.Rows[0].Cells[0].Paragraphs[0];
        paragraph.Text = "Paragraph style";
        paragraph.Edit(p => {
            p.ParagraphProperties ??= new ParagraphProperties();
            p.ParagraphProperties.ParagraphStyleId = new ParagraphStyleId {
                Val = inheritedParagraph ? "DerivedCellBlue" : "CellBlue"
            };
        });
        if (direct) paragraph.Color = OfficeColor.Parse("00FF00");
        using WordDocument restored = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        Assert.Equal(OfficeColor.Parse(direct ? "00FF00" : "0000FF"), restored.Tables[0].Rows[0].Cells[0].Paragraphs[0].Color);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public void LegacyDoc_TableHierarchy_MatchesWordIgnoringNormalTableChildProperties(int tableMode) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, tableMode is 0 or 3 ? WordTableStyle.TableNormal : WordTableStyle.TableGrid);
        WordPartXml.EditStyles(document, styles => {
            Style normal = styles.Elements<Style>().Single(s => s.StyleId?.Value == "TableNormal");
            normal.StyleRunProperties = new StyleRunProperties(new Color { Val = "FF0000" });
            normal.StyleParagraphProperties = new StyleParagraphProperties(new SpacingBetweenLines { Before = "180" });
            normal.GetFirstChild<StyleTableProperties>()!.Shading = new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" };
            normal.GetFirstChild<StyleTableProperties>()!.TableCellMarginDefault!.TopMargin =
                new TopMargin { Width = "144", Type = TableWidthUnitValues.Dxa };
            if (tableMode == 2) {
                styles.Append(new Style(new StyleName { Val = "Normal Grid Child" }, new BasedOn { Val = "TableGrid" }) {
                    Type = StyleValues.Table, StyleId = "NormalGridChild", CustomStyle = true
                });
            }
        });
        if (tableMode == 3) table.Edit(t => t.TableProperties!.TableStyle = null);
        if (tableMode == 2) table.Edit(t => t.TableProperties!.TableStyle = new TableStyle { Val = "NormalGridChild" });
        table.Rows[0].Cells[0].Paragraphs[0].Text = "Inherited defaults";
        using WordDocument restored = WordDocument.Load(new MemoryStream(document.ToBytes(new WordSaveOptions { Format = WordFileFormat.Doc })));
        WordTableCell cell = restored.Tables[0].Rows[0].Cells[0];
        Assert.Null(cell.ShadingFillColor);
        Assert.Equal((short)0, checked((short?)(cell.MarginTop?.ToTwips())));
        Assert.Null(cell.Paragraphs[0].Color);
        Assert.Equal(0, checked((int?)(cell.Paragraphs[0].LineSpacingBefore?.ToTwips())) ?? 0);
    }
}
