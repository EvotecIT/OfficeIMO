using DocumentFormat.OpenXml;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartDataSourceIntegrityTests {
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.Pie)]
    public void Update_ReplacesNumericCategoriesAndRestoresMissingValuesInSchemaOrder(OfficeChartType kind) {
        using ExcelDocument original = ExcelDocument.Create();
        // The reloaded chart no longer carries the range it was created from, so pass it explicitly.
        ExcelChartDataRange dataRange = original.AddSheet("Summary").AddChart(kind, Data(kind), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 }).DataRange!;
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            var series = part.ChartSpace.Descendants<OpenXmlCompositeElement>().Single(e => e.LocalName == "ser");
            series.AddChild(new C.SeriesText(new C.NumericValue { Text = "Literal title" }), true);
            series.AddChild(new C.CategoryAxisData(new C.NumberLiteral(new C.FormatCode { Text = "General" },
                new C.PointCount { Val = 2 }, new C.NumericPoint { Index = 0, NumericValue = new C.NumericValue { Text = "1" } },
                new C.NumericPoint { Index = 1, NumericValue = new C.NumericValue { Text = "2" } })), true);
            series.RemoveAllChildren<C.Values>();
            if (kind == OfficeChartType.Line) series.AddChild(new C.Smooth { Val = false }, true);
            part.ChartSpace.Save();
        });
        Assert.Empty(document.ValidateDocument());
        document.Sheets[0].Charts.Single().UpdateData(Data(kind), dataRange);
        using (var snapshot = SdkPackageSnapshot.Open(document)) {
            var series = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<OpenXmlCompositeElement>().Single(e => e.LocalName == "ser");
            Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
            Assert.Single(series.GetFirstChild<C.CategoryAxisData>()!.ChildElements);
            Assert.NotNull(series.GetFirstChild<C.CategoryAxisData>()!.GetFirstChild<C.StringReference>());
            Assert.NotNull(series.GetFirstChild<C.Values>()!.GetFirstChild<C.NumberReference>());
        }
        AssertValidAfterReopen(document);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ScatterUpdate_ReplacesStringXChoiceAndRestoresSourcesBeforeTrailingMetadata(bool missingX) {
        using ExcelDocument original = ExcelDocument.Create();
        // The reloaded chart no longer carries the range it was created from, so pass it explicitly.
        ExcelChartDataRange dataRange = original.AddSheet("Summary").AddChart(OfficeChartType.Scatter, Data(OfficeChartType.Scatter), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 6 }).DataRange!;
        using ExcelDocument document = SdkPackageSnapshot.EditAndLoad(original, package => {
            var part = ChartPart(package.WorkbookPart!);
            var series = part.ChartSpace.Descendants<C.ScatterChartSeries>().Single();
            series.AddChild(new C.SeriesText(new C.NumericValue { Text = "Literal title" }), true);
            series.RemoveAllChildren<C.XValues>();
            if (!missingX) series.AddChild(new C.XValues(new C.StringLiteral(new C.PointCount { Val = 2 },
                new C.StringPoint { Index = 0, NumericValue = new C.NumericValue { Text = "1" } },
                new C.StringPoint { Index = 1, NumericValue = new C.NumericValue { Text = "2" } })), true);
            series.RemoveAllChildren<C.YValues>();
            series.AddChild(new C.Smooth { Val = false }, true);
            series.AddChild(new C.ScatterSerExtensionList(), true);
            part.ChartSpace.Save();
        });
        Assert.Empty(document.ValidateDocument());
        document.Sheets[0].Charts.Single().UpdateData(Data(OfficeChartType.Scatter), dataRange);
        using (var snapshot = SdkPackageSnapshot.Open(document)) {
            var series = ChartPart(snapshot.WorkbookPart).ChartSpace.Descendants<C.ScatterChartSeries>().Single();
            Assert.Single(series.GetFirstChild<C.SeriesText>()!.ChildElements);
            Assert.Single(series.GetFirstChild<C.XValues>()!.ChildElements);
            Assert.NotNull(series.GetFirstChild<C.XValues>()!.GetFirstChild<C.NumberReference>());
            Assert.NotNull(series.GetFirstChild<C.YValues>()!.GetFirstChild<C.NumberReference>());
            Assert.Equal("extLst", series.LastChild!.LocalName);
        }
        AssertValidAfterReopen(document);
    }

    private static DocumentFormat.OpenXml.Packaging.ChartPart ChartPart(DocumentFormat.OpenXml.Packaging.WorkbookPart workbook) =>
        workbook.WorksheetParts.Single(p => p.DrawingsPart != null).DrawingsPart!.ChartParts.Single();

    private static ExcelChartData Data(OfficeChartType kind) => new ExcelChartData(new[] { "1", "2" },
        new[] { new ExcelChartSeries("Updated", new[] { 5d, 6d }, kind) });

    private static void AssertValidAfterReopen(ExcelDocument document) {
        Assert.Empty(document.ValidateDocument());
        using var stream = new MemoryStream();
        document.Save(stream);
        stream.Position = 0;
        using ExcelDocument reopened = ExcelDocument.Load(stream);
        Assert.Empty(reopened.ValidateDocument());
    }
}
