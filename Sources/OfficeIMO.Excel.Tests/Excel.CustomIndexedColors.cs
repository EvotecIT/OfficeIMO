using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.ContentSafety;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.OpenXml.Internal;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelCustomIndexedColorTests {
    [Fact]
    public void Workbook_palette_colors_reach_cell_inspection_visual_snapshots_and_saved_readback() {
        using var created = ExcelDocument.Create();
        ExcelDocument document = created;
        var sheet = document.AddSheet("Palette");
        sheet.Cell(1, 1).SetValue("Custom palette");
        sheet.Cell(1, 1).SetColor(global::OfficeIMO.OfficeColor.Parse("112233")).SetFillColor(global::OfficeIMO.OfficeColor.Parse("445566"))
            .SetBorder(ExcelCellBorders.Bottom, ExcelBorderStyle.Thin, global::OfficeIMO.OfficeColor.Parse("778899"));
        uint styleIndex = sheet.TryGetExistingCell(1, 1)!.StyleIndex!.Value;
        using var edited = SdkPackageSnapshot.EditAndLoad(document, package => {
            var styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            var format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)styleIndex);
            styles.Fonts!.Elements<Font>().ElementAt((int)format.FontId!.Value).Color = new Color { Indexed = 0U };
            styles.Fills!.Elements<Fill>().ElementAt((int)format.FillId!.Value).PatternFill!.ForegroundColor = new ForegroundColor { Indexed = 1U };
            var bottom = styles.Borders!.Elements<Border>().ElementAt((int)format.BorderId!.Value).BottomBorder!;
            bottom.RemoveAllChildren<Color>(); bottom.Append(new Color { Indexed = 2U });
            styles.Colors = new Colors(new IndexedColors(new RgbColor { Rgb = "FF112233" },
                new RgbColor { Rgb = "FF445566" }, new RgbColor { Rgb = "FF778899" }));
        });
        document = edited;
        sheet = edited["Palette"];

        AssertPaletteStyle(sheet.Cell(1, 1).GetStyle());
        AssertPaletteStyle(Assert.Single(Assert.Single(document.Inspect().Worksheets).Cells).Style!);
        AssertPaletteStyle(Assert.Single(sheet.Range("A1").CreateVisualSnapshot().Cells).Style);
        using var saved = new MemoryStream(); document.Save(saved); saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        AssertPaletteStyle(reopened.Sheets[0].Cell(1, 1).GetStyle());
        Assert.Empty(reopened.ValidateOpenXml());
    }

    [Fact]
    public void Custom_palette_resolution_applies_tint_and_observes_palette_edits_without_changing_default_colors() {
        OfficeXmlNode styles = ExcelGridMarkup.Parse("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
            + "<colors><indexedColors><rgbColor rgb=\"FF112233\"/></indexedColors></colors></styleSheet>");
        OfficeXmlNode entry = ExcelStylesheet.StyleChildren(ExcelStylesheet.IndexedPalette(styles), "rgbColor").Single();
        string? Resolve(string color) => ExcelThemeColorResolver.Resolve(
            ExcelGridMarkup.Parse("<color xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" " + color + "/>"),
            () => OfficeXmlNode.None, ExcelStylesheet.IndexedPalette(styles));
        Assert.Equal("FF112233", Resolve("indexed=\"0\""));
        Assert.Equal("FFFFFFFF", Resolve("indexed=\"0\" tint=\"1\""));
        entry.SetAttribute("rgb", "FFABCDEF");
        Assert.Equal("FFABCDEF", Resolve("indexed=\"0\""));
        Assert.Null(Resolve("indexed=\"" + uint.MaxValue + "\""));
        ExcelStylesheet.StyleCollection(styles, "colors").Remove();
        Assert.Equal("FF000000", Resolve("indexed=\"0\""));
    }

    [Fact]
    public void Content_safety_inspection_uses_the_workbook_palette_for_indexed_font_colors() {
        using var document = ExcelDocument.Create();
        var sheet = document.AddSheet("Palette");
        sheet.Cell(1, 1).SetValue("Concealed text");
        sheet.Cell(1, 1).SetColor(global::OfficeIMO.OfficeColor.Parse("112233"));
        uint styleIndex = sheet.TryGetExistingCell(1, 1)!.StyleIndex!.Value;
        byte[] bytes = SdkPackageSnapshot.Edit(document.ToBytes(ExcelFileFormat.Xlsx), package => {
            var styles = package.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
            CellFormat format = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)styleIndex);
            styles.Fonts!.Elements<Font>().ElementAt((int)format.FontId!.Value).Color = new Color { Indexed = 2U };
            styles.Colors = new Colors(new IndexedColors(new RgbColor { Rgb = "FF000000" },
                new RgbColor { Rgb = "FF000000" }, new RgbColor { Rgb = "FFFFFFFF" }));
        });
        Assert.Contains(ExcelDocument.InspectContentSafety(bytes, "palette.xlsx").Findings,
            finding => finding.Kind == OfficeContentConcealmentKind.LowContrastText
                && finding.Location.IndexOf("Cell(A1)", StringComparison.Ordinal) >= 0);
    }

    private static void AssertPaletteStyle(ExcelCellStyleInfo style) {
        Assert.Equal("FF112233", style.FontColorArgb);
        Assert.Equal("FF445566", style.FillColorArgb);
        Assert.Equal("FF778899", style.Border!.Bottom!.ColorArgb);
    }
}
