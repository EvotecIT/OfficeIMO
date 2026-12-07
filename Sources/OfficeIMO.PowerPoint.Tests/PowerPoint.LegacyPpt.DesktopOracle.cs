using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointLegacyDesktopOracleTests {
    [Fact]
    public void ReadsAndConvertsNotesPictureAndTableFromAPowerPointCreatedPpt() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "DesktopLegacyOracle", "Workshop.ppt");
        using (var imported = PowerPointDocument.Load(source)) {
            AssertWorkshop(imported);
        }

        string destination = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pptx");
        try {
            PowerPointDocument.Convert(source, destination, new PowerPointDocumentConversionOptions {
                CompatibilityMode = OfficeCompatibilityMode.BestEffort,
                LossPolicy = OfficeConversionLossPolicy.Allow
            });
            using var converted = PowerPointDocument.Load(destination);
            AssertWorkshop(converted);
        } finally {
            File.Delete(destination);
        }
    }

    private static void AssertWorkshop(PowerPointDocument presentation) {
        // Observations from a read-only reopen in desktop PowerPoint.
        PowerPointSlide slide = Assert.Single(presentation.Slides);
        Assert.Contains(slide.TextBoxes, box => box.Text == "Workshop inventory");
        Assert.Equal("Counted at the workshop", slide.Notes.Text);
        Assert.NotEmpty(Assert.Single(slide.Images).GetImageBytes());
        PowerPointTable table = Assert.Single(slide.Tables);
        Assert.Equal(new[] { "Material", "Quantity", "Birch", "17" },
            table.Rows.SelectMany(row => row.Cells).Select(cell => cell.Text));
    }
}
