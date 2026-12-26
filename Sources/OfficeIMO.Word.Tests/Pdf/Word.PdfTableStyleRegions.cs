using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    // The table has three rows and three columns. Each digit tells how many rows a vertical rule runs along, or how many
    // columns a horizontal one, from the left or top edge of the table to the other. Where the region hides a rule, the
    // table has all of them.
    [Theory]
    [InlineData("firstRow", "left right", "single", 15, "1001", "0000")]
    [InlineData("firstRow", "insideV", "single", 15, "0110", "0000")]
    [InlineData("firstCol", "top bottom", "single", 15, "0000", "1001")]
    [InlineData("firstCol", "insideH", "single", 15, "0000", "0110")]
    [InlineData("band1Horz", "top bottom", "single", 15, "0000", "3030")]
    [InlineData("band1Horz", "insideH", "single", 15, "0000", "0300")]
    [InlineData("band1Vert", "left right", "single", 15, "3030", "0000")]
    [InlineData("band1Vert", "insideV", "single", 15, "0300", "0000")]
    [InlineData("firstCol", "insideH", "nil", 15, "3333", "3223")]
    [InlineData("firstCol", "insideH", "nil", 14, "3333", "3333")]
    public void SaveAsPdf_TableStyleRegionDrawsItsOuterRulesAtItsEdgesAndItsInnerOnesBetweenItsCells(string region, string sides, string rule,
        int layout, string vertical, string horizontal) {
        string all = rule == "nil" ? "<w:tblBorders>" + RegionRules("top left bottom right insideH insideV", "single") + "</w:tblBorders>" : "";
        using PdfPigDocument pdf = RenderTextFlow(RegionTable(region), RegionStyle("<w:tblStyleRowBandSize w:val=\"2\"/><w:tblStyleColBandSize w:val=\"2\"/>" + all,
            "<w:tblStylePr w:type=\"" + region + "\"><w:tcPr><w:tcBorders>" + RegionRules(sides, rule) + "</w:tcBorders></w:tcPr></w:tblStylePr>"), compatibilityMode: layout);
        Assert.Equal((vertical, horizontal), ReadRegionRules(pdf));
    }

    // The first cell belongs to the first row and to the first column. The row comes first.
    [Fact]
    public void SaveAsPdf_FirstRowOfATableStyleWinsOverItsFirstColumn() {
        using PdfPigDocument pdf = RenderTextFlow(RegionTable("firstRow firstCol"), RegionStyle("",
            "<w:tblStylePr w:type=\"firstRow\"><w:rPr><w:color w:val=\"FF0000\"/></w:rPr><w:tcPr><w:tcBorders>" + RegionRules("top", "single") + "</w:tcBorders></w:tcPr></w:tblStylePr>" +
            "<w:tblStylePr w:type=\"firstCol\"><w:rPr><w:color w:val=\"0000FF\"/></w:rPr><w:tcPr><w:tcBorders>" + RegionRules("top", "nil") + "</w:tcBorders></w:tcPr></w:tblStylePr>"));
        Assert.Equal(("0000", "3000"), ReadRegionRules(pdf));
        Assert.Equal((1D, 0D, 0D), pdf.GetPage(1).Letters[0].Color.ToRGBValues());
    }

    private static string RegionRules(string sides, string rule) =>
        string.Concat(sides.Split(' ').Select(side => "<w:" + side + " w:val=\"" + rule + "\" w:sz=\"4\" w:space=\"0\" w:color=\"000000\"/>"));

    // The second row has only a middle cell. It stands between the outer rules of the table, and nothing is drawn beside it.
    [Theory]
    [InlineData("top left bottom right insideH insideV", "2332")]
    [InlineData("top bottom insideH insideV", "0220")]
    [InlineData("top left bottom right insideH", "2112")]
    public void SaveAsPdf_RowThatLeavesOutColumnsHasOuterRulesBesideItsCells(string sides, string vertical) {
        string cell = GeometryCell(2000, "", GeometryLine("Cell")), full = "<w:tr>" + cell + cell + cell + "</w:tr>";
        using PdfPigDocument pdf = RenderTextFlow(GeometryTable("<w:tblBorders>" + RegionRules(sides, "single") + "</w:tblBorders>", new[] { 2000, 2000, 2000 }, full +
            "<w:tr><w:trPr><w:gridBefore w:val=\"1\"/><w:gridAfter w:val=\"1\"/><w:wBefore w:w=\"2000\" w:type=\"dxa\"/><w:wAfter w:w=\"2000\" w:type=\"dxa\"/></w:trPr>" +
            cell + "</w:tr>" + full), "");
        Assert.Equal(vertical, ReadRegionRules(pdf).Vertical);
    }

    private static string RegionStyle(string table, string regions) =>
        "<w:style w:type=\"table\" w:styleId=\"Regions\"><w:name w:val=\"Regions\"/><w:tblPr>" + table + "</w:tblPr>" + regions + "</w:style>";

    private static string RegionTable(string regions) {
        string Look(string name, string region, bool negated = false) => " w:" + name + "=\"" + (regions.Contains(region) != negated ? 1 : 0) + "\"";
        string row = "<w:tr>" + string.Concat(Enumerable.Repeat(GeometryCell(2000, "", GeometryLine("Cell")), 3)) + "</w:tr>";
        return GeometryTable("<w:tblStyle w:val=\"Regions\"/>", new[] { 2000, 2000, 2000 }, row + row + row).Replace("</w:tblPr>",
            "<w:tblLook" + Look("firstRow", "firstRow") + Look("lastRow", "lastRow") + Look("firstColumn", "firstCol") + Look("lastColumn", "lastCol") +
            Look("noHBand", "Horz", negated: true) + Look("noVBand", "Vert", negated: true) + "/></w:tblPr>");
    }

    private static (string Vertical, string Horizontal) ReadRegionRules(PdfPigDocument pdf) {
        var page = pdf.GetPage(1);
        double left = page.Letters[0].StartBaseLine.X, top = page.Letters[0].StartBaseLine.Y, row = 20D, column = 100D;
        var vertical = new HashSet<(int Edge, int Row)>();
        var horizontal = new HashSet<(int Edge, int Column)>();
        foreach (var path in page.Paths) {
            if (!path.IsStroked && !path.IsFilled || path.GetBoundingRectangle() is not { } box) continue;
            for (int cell = 0; cell < 3; cell++) {
                double x = left + (cell + .4D) * column, y = top + 5D - cell * row;
                if (box.Height > box.Width) {
                    if (box.Bottom < y && box.Top > y) vertical.Add(((int)Math.Round((box.Left - left) / column), cell));
                } else if (box.Left < x && box.Right > x) {
                    horizontal.Add(((int)Math.Round((top + row / 2D - box.Bottom) / row), cell));
                }
            }
        }
        string Digits(HashSet<(int Edge, int)> rules) => string.Concat(Enumerable.Range(0, 4).Select(edge => rules.Count(rule => rule.Edge == edge)));
        return (Digits(vertical), Digits(horizontal));
    }
}
