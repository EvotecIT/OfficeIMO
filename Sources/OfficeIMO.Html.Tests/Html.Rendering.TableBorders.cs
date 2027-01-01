using System;
using System.Collections.Generic;
using System.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    private static (double Width, OfficeColor Color)? DrawnBorderSide(HtmlRenderPage page, string source, string side) =>
        DrawnBorderSide(EnumerateRenderVisuals(page.Scene).OfType<HtmlRenderShape>(), source, side);

    /// <summary>The width and color of the outer band of one side, whether its border is one outline or cut at the corners.</summary>
    private static (double Width, OfficeColor Color)? DrawnBorderSide(IEnumerable<HtmlRenderShape> shapes, string source, string side) {
        foreach (HtmlRenderShape drawn in shapes) {
            OfficeShape shape = drawn.Shape;
            if (shape.StrokeWidth > 0D && shape.StrokeColor is { } stroke && (drawn.Source == source || drawn.Source == source + ":border-" + side))
                return (shape.StrokeWidth, stroke);
            if (shape.FillColor is not { } fill || drawn.Source?.StartsWith(source + ":border", StringComparison.Ordinal) != true) continue;
            var band = new List<OfficePoint>();
            foreach (OfficePathCommand command in shape.PathCommands) {
                if (command.Kind == OfficePathCommandKind.MoveTo) band.Clear();
                if (command.Kind != OfficePathCommandKind.Close) {
                    band.Add(command.Point);
                    continue;
                }
                double left = band.Min(point => point.X), right = band.Max(point => point.X), top = band.Min(point => point.Y), bottom = band.Max(point => point.Y);
                bool found = side switch {
                    "left" => left < 0.01D && right <= drawn.Width / 2D,
                    "right" => right > drawn.Width - 0.01D && left >= drawn.Width / 2D,
                    "top" => top < 0.01D && bottom <= drawn.Height / 2D,
                    _ => bottom > drawn.Height - 0.01D && top >= drawn.Height / 2D
                };
                if (found) return (Math.Round(side is "left" or "right" ? right - left : bottom - top, 3), fill);
            }
        }
        return null;
    }

    private static OfficeRasterImage RasterizeBorders(string body) {
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<!DOCTYPE html><style>body{margin:0}table{border-collapse:collapse}td{padding:0;width:40px;height:20px}</style>" + body,
            new HtmlRenderOptions { Mode = HtmlRenderMode.Continuous, ViewportWidth = 200D, ViewportHeight = 120D, Margins = HtmlRenderMargins.All(0D) });
        return OfficeDrawingRasterRenderer.Render(rendered.Pages[0].CreateDrawing());
    }

    [Theory]
    [InlineData("border:1px solid windowtext", 0x000000)]
    [InlineData("border:1px solid GrayText", 0x808080)]
    public void BorderColor_AcceptsSystemColors(string border, int expected) {
        OfficeRasterImage raster = RasterizeBorders("<div style='width:40px;height:20px;" + border + "'></div>");

        Assert.Equal(OfficeColor.FromRgb((byte)(expected >> 16), (byte)(expected >> 8), (byte)expected), raster.GetPixel(20, 0));
    }

    [Theory]
    // A rule between the columns, between the rows, at the left and at the top of the table.
    [InlineData("rules='all' border='1'", true, true, true, true)]
    [InlineData("rules='all'", true, true, false, false)]
    [InlineData("rules='cols'", true, false, false, false)]
    [InlineData("rules='rows'", false, true, false, false)]
    [InlineData("rules='rows' frame='vsides'", false, true, true, false)]
    [InlineData("rules='nonsense'", false, false, false, false)]
    [InlineData("rules='all' border='1' style='border:0'", true, true, true, true)]
    public void TableRulesAndFrame_DrawTheLinesTheyName(string attributes, bool betweenColumns, bool betweenRows, bool left, bool top) {
        OfficeRasterImage raster = RasterizeBorders("<table cellspacing='0' " + attributes + "><tr><td></td><td></td></tr><tr><td></td><td></td></tr></table>");

        Assert.Equal((betweenColumns, betweenRows, left, top), (Dark(35, 55, 10, 11), Dark(20, 21, 15, 30), Dark(0, 2, 10, 11), Dark(20, 21, 0, 2)));

        bool Dark(int fromX, int toX, int fromY, int toY) {
            for (int x = fromX; x < toX; x++)
                for (int y = fromY; y < toY; y++)
                    if (raster.GetPixel(x, y).R < 128) return true;
            return false;
        }
    }

    [Fact]
    public void LegacyTableBorder_IsRaisedAroundSunkenCellsOrTakesItsColor() {
        const string table = "<table id='t' style='border-collapse:separate' border='4'{0}><tr><td id='c'></td></tr></table>";
        HtmlRenderDocument plain = RenderFlex(string.Format(System.Globalization.CultureInfo.InvariantCulture, table, ""), 200D);
        HtmlRenderDocument colored = RenderFlex(string.Format(System.Globalization.CultureInfo.InvariantCulture, table, " bordercolor='#3366cc'"), 200D);

        (double Width, OfficeColor Color) tableTop = DrawnBorderSide(plain.Pages[0], "table#t", "top")!.Value, tableBottom = DrawnBorderSide(plain.Pages[0], "table#t", "bottom")!.Value;
        (double Width, OfficeColor Color) cellTop = DrawnBorderSide(plain.Pages[0], "td#c", "top")!.Value, cellBottom = DrawnBorderSide(plain.Pages[0], "td#c", "bottom")!.Value;
        Assert.Equal((4D, 1D), (tableTop.Width, cellTop.Width));
        Assert.True(tableTop.Color.R > tableBottom.Color.R && cellTop.Color.R < cellBottom.Color.R);
        Assert.Equal((4D, OfficeColor.FromRgb(0x33, 0x66, 0xCC)), DrawnBorderSide(colored.Pages[0], "table#t", "top"));
        Assert.Equal((1D, OfficeColor.FromRgb(0x33, 0x66, 0xCC)), DrawnBorderSide(colored.Pages[0], "td#c", "top"));
    }

    [Theory]
    // Authored lines keep their usual width when no border attribute sets one.
    [InlineData("bordercolor='#ff0000' style='border-style:solid'", "", 3D, 0xFF0000, false)]
    [InlineData("border='0' bordercolor='#ff0000' style='border-style:solid'", "", 0D, 0, false)]
    // The color of the table reaches cells with another text color, also when it is the text color of the table.
    [InlineData("border='1' bordercolor='black'", "color:#ff0000", 1D, 0x000000, true)]
    [InlineData("border='1' style='border:1px solid black'", "color:#ffffff", 1D, 0x000000, true)]
    public void LegacyTableBorder_CombinesWithAuthoredStyles(string table, string cell, double width, int color, bool sunken) {
        HtmlRenderDocument rendered = RenderFlex("<table id='t' " + table + "><tr><td id='c' style='" + cell + "'>Text</td></tr></table>", 200D);

        (double Width, OfficeColor Color)? side = DrawnBorderSide(rendered.Pages[0], "table#t", "top");
        if (width == 0D) Assert.Null(side);
        else Assert.Equal((width, OfficeColor.FromRgb((byte)(color >> 16), (byte)(color >> 8), (byte)color)), side);
        if (sunken) Assert.InRange(DrawnBorderSide(rendered.Pages[0], "td#c", "top")!.Value.Color.R, 0, 100);
    }

    [Fact]
    public void HalfTransparentDashes_DoNotDarkenTheCorners() {
        OfficeRasterImage raster = RasterizeBorders("<div style='width:60px;height:40px;border:6px dashed rgba(0,0,0,.5)'></div>");

        Assert.InRange(raster.GetPixel(4, 1).R, 120, 135);
        Assert.InRange(raster.GetPixel(1, 4).R, 120, 135);
    }

    [Theory]
    [InlineData("noshade style='margin:0;height:3px;background:#f00'", 3D)]
    [InlineData("style='margin:0;width:100px;aspect-ratio:2'", 52D)]
    public void HorizontalRule_KeepsTheHeightItsStylesGiveIt(string attributes, double height) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}</style><hr " + attributes + "><div id='next' style='background:#00f'>next</div>", 200D);

        Assert.Equal(height, FindFlexShape(rendered, "div#next").Y, 2);
    }

    [Theory]
    [InlineData("", 2D)]
    [InlineData(" cellspacing='5'", 5D)]
    [InlineData(" cellspacing='5' style='border-spacing:0'", 0D)]
    public void TableSpacing_IsTwoPixelsUnlessTheTableSetsIt(string attributes, double expected) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body{margin:0}td{background:#eee}</style><table" + attributes + "><tr><td id='c'>Text</td></tr></table>", 200D);

        HtmlRenderShape cell = FindFlexShape(rendered, "td#c");
        Assert.Equal((expected, expected), (cell.X, cell.Y));
    }

    [Fact]
    public void RowsWithSpanningCells_StartOnTheNextPageWithTheirPadding() {
        string rows = string.Concat(Enumerable.Range(0, 6).Select(index => "<tr><td id='span" + index + "' rowspan='2'>Group</td><td>A</td></tr><tr><td>B</td></tr>"));
        HtmlRenderDocument rendered = HtmlRenderTestDriver.Render("<style>body{margin:0}td{background:#eee;padding:10px;font:10px/20px Arial}</style><table>" + rows + "</table>",
            new HtmlRenderOptions { Mode = HtmlRenderMode.Paged, PageSize = new OfficePageSize(OfficeLength.Inches(3D), OfficeLength.Inches(177D / 96D)), HonorCssPageRules = false, Margins = HtmlRenderMargins.All(0D) });

        // Two rows of 40px and their spacing. 177px leave room for the spacing and a part of the padding of the next row.
        foreach (int index in Enumerable.Range(0, 6)) {
            HtmlRenderShape cell = Assert.Single(rendered.Pages.SelectMany(page => page.Visuals).OfType<HtmlRenderShape>(), shape => shape.Source == "td#span" + index);
            Assert.Equal(82D, cell.Height, 3);
        }
    }

    [Theory]
    // The line that covers the crossing of the thick line under the first row with the line between the columns.
    [InlineData("#r1 td{border-bottom:6px solid #f00}td{border-right:2px solid #00f}", 0xFF0000)]
    [InlineData("#r1 td{border-bottom:2px solid #f00}td{border-right:6px solid #00f}", 0x0000FF)]
    [InlineData("#r1 td{border-bottom:4px solid #f00}td{border-right:4px solid #00f}", 0x0000FF)]
    public void CollapsedLines_AreCoveredByTheStrongestLineWhereTheyCross(string css, int expected) {
        OfficeRasterImage raster = RasterizeBorders("<style>" + css + "</style><table><tr id='r1'><td></td><td></td></tr><tr><td></td><td></td></tr></table>");

        // The crossing is where the line between the columns meets the line between the rows.
        int y = Enumerable.Range(10, 30).First(row => raster.GetPixel(20, row).R > 200 && raster.GetPixel(20, row).B < 50) + 1;
        int x = Enumerable.Range(20, 40).First(column => raster.GetPixel(column, 8).B > 200 && raster.GetPixel(column, 8).R < 50);
        Assert.Equal(OfficeColor.FromRgb((byte)(expected >> 16), (byte)(expected >> 8), (byte)expected), raster.GetPixel(x, y));
        Assert.Equal(OfficeColor.FromRgb((byte)(expected >> 16), (byte)(expected >> 8), (byte)expected), raster.GetPixel(x + 1, y));
    }

    [Fact]
    public void DashedBorder_StartsAndEndsEachSideWithADash() {
        OfficeRasterImage raster = RasterizeBorders("<div style='width:97px;height:41px;border:4px dashed #000'></div>");

        foreach (int x in new[] { 1, 103 })
            foreach (int y in new[] { 1, 47 }) Assert.True(raster.GetPixel(x, y).R < 128);
        foreach (int offset in new[] { 6, 98 }) Assert.True(raster.GetPixel(offset, 1).R < 128);
        Assert.Contains(Enumerable.Range(8, 20), x => raster.GetPixel(x, 1).R > 200);
    }

    [Theory]
    [InlineData("0.4px", 1D)]
    [InlineData(".5pt", 1D)]
    [InlineData("1.5pt", 2D)]
    [InlineData("2.9px", 2D)]
    public void BorderWidth_IsAWholeNumberOfPixelsAndNeverVanishes(string width, double expected) {
        HtmlRenderDocument rendered = RenderFlex("<div id='box' style='width:40px;height:20px;border:" + width + " solid #ff0000'></div>", 200D);

        Assert.Equal((expected, OfficeColor.FromRgb(255, 0, 0)), DrawnBorderSide(rendered.Pages[0], "div#box", "top"));
    }

    [Theory]
    [InlineData("", 2D)]
    [InlineData("size='1'", 1D)]
    [InlineData("noshade", 2D)]
    [InlineData("size='5'", 5D)]
    [InlineData("size='5' noshade", 5D)]
    public void HorizontalRule_IsAGrayLineOrASunkenBox(string attributes, double height) {
        HtmlRenderDocument rendered = RenderFlex("<!DOCTYPE html><style>body,hr{margin:0}</style><hr id='rule' " + attributes + "><div id='next' style='background:#00f'>next</div>", 200D);

        Assert.Equal(height, FindFlexShape(rendered, "div#next").Y, 2);
        (double Width, OfficeColor Color) top = DrawnBorderSide(rendered.Pages[0], "hr#rule", "top")!.Value;
        Assert.InRange(top.Color.R, 100, 170);
        Assert.Equal(height > 1D && attributes.IndexOf("noshade", StringComparison.Ordinal) < 0, DrawnBorderSide(rendered.Pages[0], "hr#rule", "bottom")?.Color.R == 238);
    }

    [Theory]
    [InlineData("separate", "", 1)]
    [InlineData("separate", " \n<!-- note -->", 1)]
    [InlineData("separate", "&nbsp;", 2)]
    [InlineData("collapse", "", 2)]
    [InlineData("separate", "", 2, ".second::before{content:'X'}")]
    [InlineData("separate", " ", 2, "td{white-space:pre}")]
    [InlineData("separate", "", 2, ".second{empty-cells:show}")]
    [InlineData("separate", "", 1, "", "empty-cells:hide;empty-cells:bogus")]
    [InlineData("separate", "", 1, "", "empty-cells:var(--missing)")]
    public void EmptyCells_AreHiddenOnlyWithSeparateBordersAndNoContent(string collapse, string content, int painted, string css = "", string style = "") {
        HtmlRenderDocument rendered = RenderFlex("<style>table{border-collapse:" + collapse + ";empty-cells:hide}td{background:#ffcc00;width:30px;height:20px}" + css + "</style><table><tr><td>A</td><td class='second' style='" + style + "'>"
            + content + "</td></tr></table>", 200D);

        Assert.Equal(painted, EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderShape>()
            .Count(shape => shape.Shape.FillColor == OfficeColor.FromRgb(0xFF, 0xCC, 0x00)));
    }
}
