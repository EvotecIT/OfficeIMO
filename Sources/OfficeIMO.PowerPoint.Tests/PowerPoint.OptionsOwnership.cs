using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointOptionsOwnershipTests {
        private sealed class OtherFormatChartOptions : OfficeChartOptions { }

        private sealed class OtherFormatTableOptions : OfficeTableOptions { }

        private sealed record Row(string Name, int Value);

        [Fact]
        public void AddChart_RejectsAnotherFormatsOptions() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            var data = new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 1d }) });

            Assert.Throws<ArgumentException>(() => slide.AddChart(OfficeChartType.ColumnClustered, data, new OtherFormatChartOptions()));
            Assert.Empty(slide.Charts);
        }

        [Fact]
        public void AddTable_RejectsAnotherFormatsOptionsAndCaptions() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            Row[] rows = { new("North", 1) };

            Assert.Throws<ArgumentException>(() => slide.AddTable(rows, new OtherFormatTableOptions()));
            Assert.Throws<NotSupportedException>(() => slide.AddTable(rows, new OfficeTableOptions { Caption = "Regions" }));
            Assert.Empty(slide.Tables);
        }

        [Fact]
        public void AddTable_AppliesPlacementStyleAndFlags() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();

            PowerPointTable table = slide.AddTable(2, 3, new PowerPointTableOptions {
                Name = "Totals",
                Left = OfficeLength.Centimeters(2), Top = OfficeLength.Centimeters(3),
                Width = OfficeLength.Centimeters(12), Height = OfficeLength.Centimeters(4),
                FirstRow = false, BandedRows = true
            });

            Assert.Equal("Totals", table.Name);
            Assert.Equal(2d, table.Left.ToCentimeters(), 3);
            Assert.Equal(12d, table.Width.ToCentimeters(), 3);
            Assert.False(table.HeaderRow);
            Assert.True(table.BandedRows);
            Assert.Throws<InvalidOperationException>(() => table.ApplyStyle("No such table style"));
        }
    }
}
