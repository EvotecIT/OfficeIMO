using DocumentFormat.OpenXml.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointTableCellFillTests {
        [Fact]
        public void ExplicitCellFillTransitionsPreserveBordersPaddingAndSchema() {
            using var source = PowerPointDocument.Create();
            var table = source.AddSlide().AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(48) });
            var cell = table.GetCell(0, 0);
            cell.BorderColor = OfficeColor.Parse("008000");
            cell.PaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
            TableCellProperties properties = cell.ReadFixtureCell().TableCellProperties!;
            properties.AddChild(new ExtensionList(), true);
            cell.SetFixtureCellProperties(properties);
            cell.FillColor = OfficeColor.Parse("FF0000");
            cell.NoFill = true;
            Assert.Null(cell.FillColor);
            Assert.True(cell.NoFill);
            Assert.Empty(source.ValidateWithSchema());
            cell.FillColor = OfficeColor.Parse("0000FF");
            Assert.False(cell.NoFill);
            Assert.Equal(OfficeColor.Parse("0000FF"), cell.FillColor);
            Assert.Empty(source.ValidateWithSchema());
            cell.FillColor = null;
            Assert.Null(cell.FillColor);
            Assert.False(cell.NoFill);
            cell.NoFill = true;
            cell.NoFill = false;
            Assert.False(cell.NoFill);
            Assert.Equal(OfficeColor.Parse("008000"), cell.BorderColor);
            Assert.Equal(4, cell.PaddingLeft?.ToPoints());
            Assert.NotNull(cell.ReadFixtureCell().TableCellProperties!.GetFirstChild<ExtensionList>());
            Assert.Empty(source.ValidateWithSchema());
        }
    }
}
