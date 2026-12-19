using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelThemeRoleColorTests {
    [Fact]
    public void ALoadedWorkbookAcceptsThemeRolesWhereverAColorCanBeSet() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Data").Cell(1, 1).Value("Ready");
        using ExcelDocument document = ExcelDocument.Load(new MemoryStream(created.ToBytes()));
        ExcelSheet sheet = document["Data"];

        sheet.Cell(1, 1).Color = OfficeColor.Accent1;
        sheet.Cell(1, 1).FillColor(OfficeColor.Success);
        sheet.AddShape("C3", new ExcelShapeOptions { Fill = OfficeShapeFill.Solid(OfficeColor.Accent2) });

        using ExcelDocument reloaded = ExcelDocument.Load(new MemoryStream(document.ToBytes()));
        ExcelCell cell = reloaded["Data"].Cell(1, 1);
        Assert.Equal(OfficeTheme.Default.Palette.Success, cell.FillColor);
        Assert.NotNull(cell.Color);
        Assert.Single(reloaded["Data"].Shapes);
    }
}
