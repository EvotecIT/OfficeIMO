using DocumentFormat.OpenXml.Packaging;
using A = DocumentFormat.OpenXml.Drawing;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointTableCellFormatting {
        [Fact]
        public void Hidden_borders_can_be_restored_without_conflicting_fills_or_changing_other_edges() {
            using var presentation = PowerPointDocument.Create();
            var cell = presentation.AddSlide().AddTable(1,1).GetCell(0, 0);
            cell.Text = "Preserved"; cell.FillColor = OfficeColor.Parse("ABCDEF");
            cell.Borders(PowerPointTableCellBorders.All, OfficeColor.Parse("123456"), global::OfficeIMO.OfficeLength.Points(1));
            cell.HideBorders(PowerPointTableCellBorders.Right | PowerPointTableCellBorders.Bottom);
            cell.Borders(PowerPointTableCellBorders.Bottom, OfficeColor.Parse("FF0000"), global::OfficeIMO.OfficeLength.Points(3));
            Assert.Throws<ArgumentOutOfRangeException>(() => cell.Borders(PowerPointTableCellBorders.Top, OfficeColor.Parse("00FF00"), global::OfficeIMO.OfficeLength.Points(1584.25)));
            Assert.Throws<ArgumentOutOfRangeException>(() => cell.HideBorders((PowerPointTableCellBorders)128));
            using var saved = new MemoryStream(); presentation.Save(saved); saved.Position = 0;
            using (var reopened = PowerPointDocument.Load(saved)) {
                Assert.Empty(reopened.ValidateWithSchema());
                var output = reopened.Slides.Single().Tables.Single().GetCell(0, 0);
                Assert.Equal("Preserved", output.Text); Assert.Equal(OfficeColor.Parse("ABCDEF"), output.FillColor);
            }
            saved.Position = 0; using var package = PresentationDocument.Open(saved, false);
            var properties = package.PresentationPart!.SlideParts.Single().Slide.Descendants<A.TableCell>().Single().TableCellProperties!;
            Assert.NotNull(properties.RightBorderLineProperties!.GetFirstChild<A.NoFill>());
            Assert.Null(properties.BottomBorderLineProperties!.GetFirstChild<A.NoFill>());
            Assert.Equal("FF0000", properties.BottomBorderLineProperties.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal(38100, properties.BottomBorderLineProperties.Width!.Value);
            Assert.Equal("123456", properties.TopBorderLineProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);
            Assert.Equal(12700, properties.TopBorderLineProperties.Width!.Value);
        }

        [Fact]
        public void ACellWithoutTextIsAsHighAsALineOfItsFontSize() {
            using var presentation = PowerPointDocument.Create();
            PowerPointTable table = presentation.AddSlide().AddTable(1, 2, new PowerPointTableOptions { Width = OfficeLength.Points(200), Height = OfficeLength.Points(10) });
            foreach (PowerPointTableCell cell in table.Rows[0].Cells) {
                cell.PaddingTop = cell.PaddingBottom = OfficeLength.Zero;
                cell.FontSize = OfficeLength.Points(10);
            }
            table.GetCell(0, 0).Text = "Text";

            // PowerPoint drops the empty run and takes the size of the paragraph mark, or 18 points without one.
            Assert.Equal("1000", table.GetCell(0, 1).Element.Descendants(OfficeXmlNamespaces.DrawingML, "endParaRPr").Single().Attribute("sz"));
            Assert.InRange(PowerPointSlideImageRenderer.MeasureShownTableHeight(table), 11D, 13D);
            table.GetCell(0, 1).FontSize = null;
            Assert.InRange(PowerPointSlideImageRenderer.MeasureShownTableHeight(table), 20D, 23D);
        }

        [Fact]
        public void CanSetTableCellBordersAndPadding() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointTable table = slide.AddTable(2,2);
                PowerPointTableCell cell = table.GetCell(0, 0);
                cell.Text = "Header";
                cell.Borders(PowerPointTableCellBorders.All, OfficeColor.Parse("FF0000"), global::OfficeIMO.OfficeLength.Points(1.5));
                cell.PaddingLeft = global::OfficeIMO.OfficeLength.Points(4);
                cell.PaddingRight = global::OfficeIMO.OfficeLength.Points(4);
                cell.PaddingTop = global::OfficeIMO.OfficeLength.Points(3);
                cell.PaddingBottom = global::OfficeIMO.OfficeLength.Points(3);
                presentation.Save();
            }

            using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                PowerPointTableCell cell = presentation.Slides.Single().Tables.First().GetCell(0, 0);
                Assert.Equal(OfficeColor.Parse("FF0000"), cell.BorderColor);
                Assert.Equal(4, cell.PaddingLeft?.ToPoints() ?? 0, 2);
                Assert.Equal(4, cell.PaddingRight?.ToPoints() ?? 0, 2);
                Assert.Equal(3, cell.PaddingTop?.ToPoints() ?? 0, 2);
                Assert.Equal(3, cell.PaddingBottom?.ToPoints() ?? 0, 2);
            }

            using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                A.TableCell cell = document.PresentationPart!.SlideParts.First().Slide
                    .Descendants<A.TableCell>()
                    .First();
                int? width = cell.TableCellProperties?.LeftBorderLineProperties?.Width?.Value;
                Assert.Equal((int)Math.Round(1.5 * 12700), width);
            }

            File.Delete(filePath);
        }

        [Fact]
        public void CanSetTableCellParagraphsThroughFriendlyApi() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointTable table = slide.AddTable(1,1);
                    PowerPointTableCell cell = table.GetCell(0, 0);
                    IReadOnlyList<PowerPointParagraph> paragraphs = cell.SetParagraphs(new[] { "First", "Second" }, paragraph => {
                        paragraph.LineSpacing(OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(18)));
                    });
                    paragraphs[0].AddText(" bold").Bold = true;
                    presentation.Save();
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    PowerPointTableCell cell = presentation.Slides.Single().Tables.First().GetCell(0, 0);
                    Assert.Equal(new[] { "First bold", "Second" }, cell.Paragraphs.Select(paragraph => paragraph.Text).ToArray());
                    Assert.Equal(18D, cell.Paragraphs[0].LineSpacing?.Height?.ToPoints());
                    Assert.True(cell.Paragraphs[0].Runs.Last().Bold);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetTableCellListsThroughFriendlyApi() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");

            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointTable table = slide.AddTable(1,1);
                    PowerPointTableCell cell = table.GetCell(0, 0);
                    cell.SetBullets(new[] { "First bullet", "Second bullet" }, configure: paragraph => {
                        paragraph.BulletSize(global::OfficeIMO.OfficeLength.Points(11));
                    });
                    cell.AddNumberedList(new[] { "First number", "Second number" }, PowerPointNumberingScheme.AlphaLowerCharacterPeriod, start: 2);
                    presentation.Save();
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    PowerPointTableCell cell = presentation.Slides.Single().Tables.First().GetCell(0, 0);
                    PowerPointParagraph[] paragraphs = cell.Paragraphs.ToArray();

                    Assert.Equal(new[] { "First bullet", "Second bullet", "First number", "Second number" }, paragraphs.Select(paragraph => paragraph.Text).ToArray());
                    Assert.Equal("\u2022", paragraphs[0].BulletCharacter);
                    Assert.Equal(11, paragraphs[0].BulletSize?.ToPoints());
                    Assert.Equal(18D, paragraphs[0].IndentStart?.ToPoints());
                    Assert.Equal(-18D, paragraphs[0].FirstLineIndent?.ToPoints());
                    Assert.True(paragraphs[2].IsNumbered);
                    Assert.Equal(2, paragraphs[2].NumberingStartAt);
                    Assert.True(paragraphs[3].IsNumbered);
                    // PowerPoint starts again at one for an item without the start value of its list.
                    Assert.Equal(2, paragraphs[3].NumberingStartAt);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }
    }
}
