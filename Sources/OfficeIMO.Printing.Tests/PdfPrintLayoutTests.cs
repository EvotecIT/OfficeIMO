using OfficeIMO.Pdf;

namespace OfficeIMO.Printing.Tests;

public sealed class PdfPrintLayoutTests {
    [Theory]
    [InlineData(6, false, 2, 3)]
    [InlineData(6, true, 3, 2)]
    [InlineData(9, false, 3, 3)]
    [InlineData(9, true, 3, 3)]
    public void LargerNUpPreservesPageOrderAndKeepsSlotsInsideAsymmetricMargins(int count, bool landscape, int columns, int rows) {
        PdfDocument document = Pages(count + 1);
        PrintPlan plan = PrintPlan.Create(document, new() {
            PageSelector = OfficePageSelector.Parse(string.Join(',', Enumerable.Range(1, count + 1).Reverse())),
            PagesPerSheet = count, PaperSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(500)),
            Orientation = landscape ? PrintOrientation.Landscape : PrintOrientation.Portrait,
            MarginLeft = OfficeLength.Points(10), MarginTop = OfficeLength.Points(20), MarginRight = OfficeLength.Points(30), MarginBottom = OfficeLength.Points(40)
        });
        Assert.Equal(2, plan.Sheets.Count);
        PrintSheet sheet = plan.Sheets[0];
        Assert.Equal(Enumerable.Range(2, count).Reverse(), sheet.Placements.Select(p => p.PageNumber));
        Assert.Equal(columns, sheet.Placements.Select(p => p.SlotX).Distinct().Count());
        Assert.Equal(rows, sheet.Placements.Select(p => p.SlotY).Distinct().Count());
        Assert.Equal(10, sheet.Placements.Min(p => p.SlotX));
        Assert.Equal(20, sheet.Placements.Min(p => p.SlotY));
        Assert.Equal(sheet.PaperSize.Width.ToPoints() - 30, sheet.Placements.Max(p => p.SlotX + p.SlotWidth), 6);
        Assert.Equal(sheet.PaperSize.Height.ToPoints() - 40, sheet.Placements.Max(p => p.SlotY + p.SlotHeight), 6);
        Assert.All(sheet.Placements, p => {
            Assert.False(p.IsClipped);
            Assert.InRange(p.X, p.SlotX, p.SlotX + p.SlotWidth - p.Width + 0.000001);
            Assert.InRange(p.Y, p.SlotY, p.SlotY + p.SlotHeight - p.Height + 0.000001);
        });
        Assert.Equal(1, Assert.Single(plan.Sheets[1].Placements).PageNumber);
    }

    [Theory]
    [InlineData(PrintAlignment.TopLeft, 0, 0)]
    [InlineData(PrintAlignment.Top, 0.5, 0)]
    [InlineData(PrintAlignment.TopRight, 1, 0)]
    [InlineData(PrintAlignment.Left, 0, 0.5)]
    [InlineData(PrintAlignment.Center, 0.5, 0.5)]
    [InlineData(PrintAlignment.Right, 1, 0.5)]
    [InlineData(PrintAlignment.BottomLeft, 0, 1)]
    [InlineData(PrintAlignment.Bottom, 0.5, 1)]
    [InlineData(PrintAlignment.BottomRight, 1, 1)]
    public void CustomPhysicalScaleUsesRequestedAnchorForBothWhitespaceAndOverflow(PrintAlignment alignment, double horizontal, double vertical) {
        foreach (double percent in new[] { 50D, 250D }) {
            PrintPlacement p = Assert.Single(Assert.Single(PrintPlan.Create(Pages(1), new() {
                PaperSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(150),OfficeIMO.OfficeLength.Points(180)), Orientation = PrintOrientation.Portrait,
                Margin = OfficeLength.Points(10), ScaleMode = PrintScaleMode.Custom, CustomScalePercent = percent, Alignment = alignment
            }).Sheets).Placements);
            Assert.Equal(percent / 100D, p.Scale);
            Assert.Equal(100 * percent / 100D, p.Width);
            Assert.Equal(120 * percent / 100D, p.Height);
            Assert.Equal(10 + (130 - p.Width) * horizontal, p.X, 6);
            Assert.Equal(10 + (160 - p.Height) * vertical, p.Y, 6);
            Assert.Equal(percent > 100, p.IsClipped);
        }
    }

    [Theory]
    [InlineData(PrintPageSubset.Odd, "5,1,3")]
    [InlineData(PrintPageSubset.Even, "2,4")]
    public void SubsetUsesOriginalPageNumbersAndRetainsSelectedOrder(PrintPageSubset subset, string expected) {
        PrintPlan plan = PrintPlan.Create(Pages(5), new() {
            PageSelector = OfficePageSelector.Parse("5,2,1,4,3"), PageSubset = subset, PagesPerSheet = 6
        });
        Assert.Equal(expected, string.Join(',', plan.SelectedPages));
        Assert.Equal(plan.SelectedPages, Assert.Single(plan.Sheets).Placements.Select(p => p.PageNumber));
    }

    [Theory]
    [InlineData(1, false)]
    [InlineData(2, true)]
    [InlineData(4, false)]
    [InlineData(6, true)]
    [InlineData(9, false)]
    public void AutomaticOrientationTurnsTheSheetWhenThatPlacesPagesLarger(int pagesPerSheet, bool landscape) {
        PdfDocument document = PdfDocument.Create(c => {
            for (int page = 0; page < pagesPerSheet; page++) c.Page(p => p.Size(OfficePageSizes.A4.Width, OfficePageSizes.A4.Height).Margin(OfficeIMO.OfficeLength.Zero));
        });
        PrintPlan automatic = PrintPlan.Create(document, new() { PagesPerSheet = pagesPerSheet });
        PrintSheet sheet = Assert.Single(automatic.Sheets);
        Assert.Equal(landscape, sheet.PaperSize.Width.ToPoints() > sheet.PaperSize.Height.ToPoints());
        PrintPlan other = PrintPlan.Create(document, new() {
            PagesPerSheet = pagesPerSheet,
            Orientation = landscape ? PrintOrientation.Portrait : PrintOrientation.Landscape
        });
        Assert.True(sheet.Placements[0].Scale > other.Sheets[0].Placements[0].Scale);
        Assert.Equal(landscape, other.Sheets[0].PaperSize.Width.ToPoints() < other.Sheets[0].PaperSize.Height.ToPoints());
    }

    [Fact]
    public void EmptySubsetAndImpossibleMarginsFailBeforeProducingSheets() {
        PdfDocument document = Pages(1);
        Assert.Throws<ArgumentException>(() => PrintPlan.Create(document, new() {
            PageSubset = PrintPageSubset.Even
        }));
        Assert.Throws<ArgumentException>(() => PrintPlan.Create(document, new() {
            PaperSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(100),OfficeIMO.OfficeLength.Points(120)), MarginLeft = OfficeLength.Points(70), MarginRight = OfficeLength.Points(60)
        }));
        Assert.Throws<ArgumentOutOfRangeException>(() => PrintPlan.Create(document, new() {
            ScaleMode = PrintScaleMode.Custom, CustomScalePercent = double.NaN
        }));
    }

    [Fact]
    public void PlanKeepsItsLayoutWhenTheOptionsChangeAfterwards() {
        var request = new PrintLayoutOptions {
            PagesPerSheet = 6, PageSubset = PrintPageSubset.Odd,
            ScaleMode = PrintScaleMode.Custom, CustomScalePercent = 20, Alignment = PrintAlignment.BottomRight,
            ColorMode = PrintColorMode.Grayscale, MarginLeft = OfficeLength.Points(24), MarginTop = OfficeLength.Points(30), MarginRight = OfficeLength.Points(36), MarginBottom = OfficeLength.Points(42)
        };
        PrintPlan plan = PrintPlan.Create(Pages(3), request);
        request.PagesPerSheet = 1; request.PageSubset = PrintPageSubset.Even;
        request.CustomScalePercent = 100; request.Alignment = PrintAlignment.TopLeft;
        request.ColorMode = PrintColorMode.Color;
        request.MarginLeft = request.MarginTop = request.MarginRight = request.MarginBottom = OfficeLength.Points(0);
        Assert.Equal(new[] { 1, 3 }, plan.SelectedPages);
        Assert.Equal(PrintColorMode.Grayscale, plan.ColorMode);
        PrintSheet sheet = Assert.Single(plan.Sheets);
        Assert.All(sheet.Placements, p => {
            Assert.Equal(0.2, p.Scale);
            Assert.Equal(p.SlotX + p.SlotWidth - p.Width, p.X, 6);
            Assert.Equal(p.SlotY + p.SlotHeight - p.Height, p.Y, 6);
        });
        Assert.Equal(24, sheet.Placements[0].SlotX);
        Assert.Equal(30, sheet.Placements[0].SlotY);
    }

    [Fact]
    public void FilledSlotsExposeTheirBoundsForClipping() {
        PrintPlan plan = PrintPlan.Create(Pages(2), new() {
            PagesPerSheet = 2, PaperSize = OfficePageSizes.A4, Orientation = PrintOrientation.Portrait, ScaleMode = PrintScaleMode.Fill, Margin = OfficeLength.Points(18)
        });
        PrintSheet sheet = Assert.Single(plan.Sheets);
        Assert.All(sheet.Placements, placement => {
            Assert.True(placement.IsClipped);
            Assert.True(placement.Width > placement.SlotWidth || placement.Height > placement.SlotHeight);
            Assert.True(placement.SlotX + placement.SlotWidth <= sheet.PaperSize.Width.ToPoints());
            Assert.True(placement.SlotY + placement.SlotHeight <= sheet.PaperSize.Height.ToPoints());
        });
    }

    [Fact]
    public void RotatedPagesAndUserUnitsUseTheirPrintedSize() {
        PdfDocument rotated = PdfDocument.Load(Pages(1).ToBytes());
        rotated.Pages.Rotate(90, OfficePageSelector.From(1));
        PrintSheet sheet = Assert.Single(PrintPlan.Create(rotated, new() { PaperSize = OfficePageSizes.A4 }).Sheets);
        Assert.True(sheet.PaperSize.Width > sheet.PaperSize.Height);
        Assert.True(sheet.Placements[0].Width > sheet.Placements[0].Height);

        PdfDocument scaled = PdfDocument.Load(System.Text.Encoding.ASCII.GetBytes(string.Join("\n",
            "%PDF-1.7", "1 0 obj", "<< /Type /Catalog /Pages 2 0 R >>", "endobj", "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /UserUnit 2 /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length 0 >>", "stream", "", "endstream", "endobj", "trailer", "<< /Root 1 0 R /Size 5 >>", "%%EOF")));
        PrintPlacement placement = PrintPlan.Create(scaled, new() {
            PaperSize = new OfficePageSize(OfficeLength.Points(1000), OfficeLength.Points(1000)), ScaleMode = PrintScaleMode.ActualSize, Margin = OfficeLength.Zero
        }).Sheets[0].Placements[0];
        Assert.Equal((600, 600, 1), (placement.Width, placement.Height, placement.Scale));
    }

    private static PdfDocument Pages(int count) => PdfDocument.Create(c => {
        for (int page = 0; page < count; page++) c.Page(p => p.Size(global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(120)).Margin(global::OfficeIMO.OfficeLength.Points(0)));
    });
}
