using OfficeIMO.Visio;
using OfficeIMO.Visio.Diagrams;
using Xunit;

namespace OfficeIMO.Tests {
    public class VisioGraphDiagramTitleLayoutTests {
        [Theory]
        [InlineData(VisioMeasurementUnit.Inches, 1D)]
        public void MultilineTitleReservesItsNativeFontHeightThroughSave(VisioMeasurementUnit unit, double scale) {
            const string text = "Service delivery\nThree editable services · prepared routes";
            string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            var theme = VisioStyleTheme.Technical();
            theme.TitleText.FontFamily = "Arial";
            theme.TitleText.FontSize = OfficeLength.Points(22D);
            theme.TitleText.TopMargin = OfficeLength.Inches(0.04D);
            theme.TitleText.BottomMargin = OfficeLength.Inches(0.04D);
            try {
                VisioDocument document = VisioDocument.Create(path)
                    .GraphDiagram("Services", graph => graph
                        .PageSize(OfficeLength.Inches((6.25D * scale).ToInches(unit)), OfficeLength.Inches((3.75D * scale).ToInches(unit)))
                        .Margins(OfficeLength.Inches(0.4D) * scale, OfficeLength.Inches(0.16D) * scale, OfficeLength.Inches(0.4D) * scale, OfficeLength.Inches(0.4D) * scale)
                        .NodeSize(OfficeLength.Inches(1.65D) * scale, OfficeLength.Inches(0.82D) * scale)
                        .Spacing(OfficeLength.Inches(1.1D) * scale, OfficeLength.Inches(0.65D) * scale)
                        .Theme(theme)
                        .Title(text, height: OfficeLength.Inches(0.45D) * scale, gap: OfficeLength.Inches(0.08D) * scale)
                        .Root("api", "API")
                        .Node("database", "Database")
                        .Edge("api", "database"));

                void Check(VisioPage page) {
                    VisioShape title = page.Shapes.Single(shape => shape.Id == "title");
                    Assert.Equal(text, title.Text);
                    Assert.True(title.Height.ToInches() > 2D * 22D / 72D);
                    Assert.Equal(5.45D, title.Width.ToInches(), 6);
                    Assert.Equal("Arial", title.TextStyle!.FontFamily);
                    Assert.Equal(22D, title.TextStyle.FontSize!.Value.ToPoints(), 6);
                    Assert.True(title.TextStyle.Bold);
                    Assert.Equal(0.04D, title.TextStyle.TopMargin!.Value.ToInches(), 6);
                    Assert.Equal(0.04D, title.TextStyle.BottomMargin!.Value.ToInches(), 6);
                    var bounds = title.GetShapeBounds();
                    Assert.True(bounds.Top.ToInches() <= page.Height.ToInches());
                    Assert.True(bounds.Bottom.ToInches() >= 0);
                    Assert.All(page.Shapes.Where(shape => shape.Id == "api" || shape.Id == "database"),
                        shape => Assert.True(bounds.Bottom.ToInches() >= shape.GetShapeBounds().Top.ToInches() + 0.08D - 0.000001D));
                }

                Check(document.Pages[0]);
                double height = document.Pages[0].Shapes.Single(shape => shape.Id == "title").Height.ToInches();
                document.Save();
                Assert.Empty(VisioValidator.Validate(path));
                VisioPage loaded = VisioDocument.Load(path).Pages[0];
                Check(loaded);
                Assert.Equal(height, loaded.Shapes.Single(shape => shape.Id == "title").Height.ToInches(), 6);
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
