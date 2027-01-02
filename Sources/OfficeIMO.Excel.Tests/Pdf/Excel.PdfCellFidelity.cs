using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Excel.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

/// <summary>Icons, bars and lines of text at the places and in the colors of PDF files that Excel made.</summary>
public sealed class ExcelPdfCellFidelityTests {
    // Excel ends a line after a hyphen in a date, and its lines are higher than those of the font. The row fits the same lines.
    [Fact]
    public void WrappedTextBreaksAfterHyphensWithTheLineDistanceOfExcel() {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Lines" });
        ExcelSheet sheet = document.Sheets[0];
        // Between the widths of "Order 2024" and "Order 2024-01", whichever font stands in for the one of the workbook.
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(10.5));
        sheet.Cell(1, 1).Value("Order 2024-01-15");
        sheet.Cell(1, 1).SetWrapText();
        sheet.Cell(2, 1).Value("Next");

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        var baselines = pdf.GetPage(1).GetWords().ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        Assert.Equal(new[] { "01-15", "2024-", "Next", "Order" }, baselines.Keys.OrderBy(word => word, StringComparer.Ordinal));
        Assert.Equal(baselines["Order"], baselines["2024-"], 2);
        Assert.Equal(15.2D, baselines["2024-"] - baselines["01-15"], 1);
        Assert.InRange(baselines["01-15"] - baselines["Next"], 13D, 17D);
    }

    [Fact]
    public void SmallNumbersWithoutAFormatKeepTheirDigitsInAnExponent() {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Small" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.ColumnWidth(1, ExcelColumnWidth.Characters(30));
        double[] values = { 3.3087224502121107E-9, 0.0000123456789, 0.00012345678912, 0.00001 };
        for (int row = 1; row <= values.Length; row++) sheet.Cell(row, 1).Value(values[row - 1]);

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        Assert.Equal(new[] { "3.30872E-09", "1.23457E-05", "0.000123457", "0.00001" },
            pdf.GetPage(1).GetWords().OrderByDescending(word => word.BoundingBox.Bottom).Select(word => word.Text));
    }

    [Fact]
    public void TheLineAfterAWrappedHeaderLineFollowsTheTextAboveIt() {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Header" });
        ExcelSheet sheet = document.Sheets[0];
        sheet.Cell(1, 1).Value("Body");
        string text = "&40Big &11" + string.Join(" ", Enumerable.Repeat("WWWWW", 12)) + " End\n\n&11Second";
        sheet.PageSetup.Header.Left.Text = text;
        sheet.PageSetup.Footer.Left.Text = text.Replace("Big", "Low").Replace("End", "Stop").Replace("Second", "Last");

        using PdfPigDocument pdf = PdfPigDocument.Open(new MemoryStream(document.ToPdf().ToBytes()));

        var baselines = pdf.GetPage(1).GetWords().Where(word => word.Text != "WWWWW").ToDictionary(word => word.Text, word => word.Letters[0].StartBaseLine.Y);
        // The workbook font has an ascent of 1.01 and a descent of 0.285, and 1.05 points lie between two lines.
        double afterLarge = 40D * 0.285D + 1.05D + 11D * 1.01D, afterSmall = 11D * (0.285D + 1.01D) + 1.05D;
        Assert.Equal(afterLarge, baselines["Big"] - baselines["End"], 0.15D);
        // The empty line has the size of the text before it, which is not that of the first line.
        Assert.Equal(afterSmall * 2D, baselines["End"] - baselines["Second"], 0.15D);
        Assert.Equal(afterLarge, baselines["Low"] - baselines["Stop"], 0.15D);
        Assert.Equal(afterSmall * 2D, baselines["Stop"] - baselines["Last"], 0.15D);
        Assert.InRange(baselines["Last"] - 21.6D - 0.85D - 11D * 0.285D, -0.15D, 0.15D);
    }

    [Theory]
    [InlineData(ExcelIconSet.FourTrafficLights, 4, "505050")]
    [InlineData(ExcelIconSet.FourRating, 4, "4A7DB1")]
    [InlineData(ExcelIconSet.ThreeStars, 3, "EAC282")]
    public void IconSetsHaveTheColorsOfExcel(ExcelIconSet iconSet, int count, string color) {
        using ExcelDocument document = ExcelDocument.Create(new ExcelCreateOptions { FirstSheetName = "Icons" });
        ExcelSheet sheet = document.Sheets[0];
        for (int row = 1; row <= count; row++) sheet.Cell(row, 1).Value(row);
        sheet.AddConditionalFormattingRule(new ExcelConditionalFormat {
            Source = ExcelConditionalFormattingSource.Office2010Extension, Range = "A1:A" + count, Type = ExcelConditionalFormatType.IconSet, IconSet = iconSet, Priority = 1,
            IconSetThresholds = Enumerable.Range(0, count).Select(index => new ExcelConditionalIconSetThreshold {
                Type = ExcelConditionalFormatThresholdType.Percent, Value = (index * 100 / count).ToString(System.Globalization.CultureInfo.InvariantCulture)
            }).ToArray()
        });

        byte[] bytes = document.ToPdf().ToBytes();

        Assert.Contains(OfficeIMO.Pdf.PdfDocument.Load(new MemoryStream(bytes)).Pages[0].GetIdentityVisualPrimitives(),
            item => item.FillColor is OfficeColor fill && $"{fill.R:X2}{fill.G:X2}{fill.B:X2}" == color);
    }

    // The widths of bars in Excel's PDF files for values from -10 to 20 in a cell with room for 87.4 points.
    [Theory]
    [InlineData(ExcelDataBarAxisPosition.Automatic, 28.4, 11.7, 30.3)]
    [InlineData(ExcelDataBarAxisPosition.Middle, 21.8, 8.8, 45.1)]
    public void NegativeBarsGrowLeftFromTheAxisInTheirOwnColor(ExcelDataBarAxisPosition position, double longer, double shorter, double axis) {
        var rule = new ExcelConditionalFormat {
            Source = ExcelConditionalFormattingSource.Office2010Extension, DataBarAxisPosition = position, DataBarMinimumLength = 0, DataBarMaximumLength = 100,
            DataBarColor = OfficeColor.FromRgb(99, 142, 198), DataBarNegativeColor = OfficeColor.Red
        };

        ExcelDataBar least = ExcelDataBar.Create(rule, -10D, -10D, 20D), other = ExcelDataBar.Create(rule, -4D, -10D, 20D), positive = ExcelDataBar.Create(rule, 5D, -10D, 20D);

        Assert.Equal(longer, least.Ratio * 87.4D, 0.8D);
        Assert.Equal(shorter, other.Ratio * 87.4D, 0.6D);
        Assert.Equal(axis, 0.96D + least.AxisRatio!.Value * 87.4D, 0.8D);
        Assert.True(least.GrowsLeft && !positive.GrowsLeft && least.StartRatio < other.StartRatio && positive.StartRatio >= least.AxisRatio);
        Assert.Equal(OfficeColor.Red, least.Color);
        Assert.Equal(rule.DataBarColor, positive.Color);
    }
}
