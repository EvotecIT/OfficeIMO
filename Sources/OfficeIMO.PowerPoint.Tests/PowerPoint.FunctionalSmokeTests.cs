using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using PptImagePartType = OfficeIMO.OfficeImageFormat;

namespace OfficeIMO.Tests {
    public class PowerPointFunctionalSmokeTests {
        private static readonly byte[] OnePixelPng = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP4/w8AAv8B/h10yjMAAAAASUVORK5CYII=");

        [Fact]
        public void CanBuildRichDeckAndValidate() {
            string filePath = CreateTempFilePath(".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.ThemeColorForAllMasters(OfficeColorRole.Accent1, OfficeColor.Parse("4472C4"));

                    PowerPointSlide slide = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
                    slide.AddTitle("Functional Smoke Test");
                    PowerPointTextBox box = slide.AddTextBox("Agenda",global::OfficeIMO.OfficeLength.Centimeters(1),global::OfficeIMO.OfficeLength.Centimeters(3),                        global::OfficeIMO.OfficeLength.Centimeters(6),global::OfficeIMO.OfficeLength.Centimeters(3));
                    box.AddList(new[] { "Shapes", "Images", "Tables", "Charts" });

                    PowerPointAutoShape rect = slide.AddRectangle(OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(7),
                        OfficeIMO.OfficeLength.Centimeters(4), OfficeIMO.OfficeLength.Centimeters(2), "Card");
                    rect.FillColor = OfficeColor.Parse("E7F7FF");
                    rect.StrokeColor = OfficeColor.Parse("007ACC");

                    using (var imageStream = new MemoryStream(OnePixelPng)) {
                        slide.AddImage(imageStream,
                            global::OfficeIMO.OfficeLength.Centimeters(8), global::OfficeIMO.OfficeLength.Centimeters(1),
                            global::OfficeIMO.OfficeLength.Centimeters(2), global::OfficeIMO.OfficeLength.Centimeters(2));
                    }

                    PowerPointTableStyleInfo style = presentation.TableStyles
                        .FirstOrDefault(s => !string.IsNullOrWhiteSpace(s.StyleId));
                    Assert.False(string.IsNullOrWhiteSpace(style.StyleId));
                    string styleName = string.IsNullOrWhiteSpace(style.Name) ? style.StyleId : style.Name;

                    PowerPointTable table = slide.AddTable(rows: 2,columns: 2,styleName: styleName,left: global::OfficeIMO.OfficeLength.Centimeters(8),top: global::OfficeIMO.OfficeLength.Centimeters(4),width: global::OfficeIMO.OfficeLength.Centimeters(6),height: global::OfficeIMO.OfficeLength.Centimeters(3),                        firstRow: true,bandedRows: true);
                    table.GetCell(0, 0).Text = "Header";
                    table.GetCell(1, 0).Text = "Value";
                    table.GetCell(0, 0).TextAutoFit(PowerPointTextAutoFit.Normal,
                        new PowerPointTextAutoFitOptions(fontScalePercent: 80, lineSpaceReductionPercent: 10));

                    PowerPointChart chart = slide.AddChart(global::OfficeIMO.OfficeLength.Centimeters(1).ToEmus(), global::OfficeIMO.OfficeLength.Centimeters(10).ToEmus(),
                        global::OfficeIMO.OfficeLength.Centimeters(10).ToEmus(), global::OfficeIMO.OfficeLength.Centimeters(5).ToEmus());
                    chart.Title("Sales");

                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    var errors = validator.Validate(document).ToList();
                    Assert.True(errors.Count == 0, FormatValidationErrors(errors));

                    PresentationPart part = document.PresentationPart!;
                    Assert.NotNull(part.TableStylesPart?.TableStyleList);
                    SlidePart slidePart = part.SlideParts.First();
                    Assert.True(slidePart.ImageParts.Any());
                    Assert.True(slidePart.ChartParts.Any());
                    Assert.True(slidePart.Slide.Descendants<A.Table>().Any());
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    PowerPointSlide slide = presentation.Slides.First();
                    Assert.True(slide.Images.Any());
                    Assert.True(slide.Tables.Any());
                    Assert.True(slide.Charts.Any());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanBuildModernThemeDeckAndValidate() {
            string filePath = CreateTempFilePath(".pptx");
            string backgroundPath = CreateTempFilePath(".png");

            try {
                File.WriteAllBytes(backgroundPath, OnePixelPng);

                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    presentation.SlideSize.Preset(PowerPointSlideSizePreset.Screen16x9);
                    presentation.ThemeName = "OfficeIMO Modern Smoke";
                    presentation.ThemeColorsForAllMasters(new Dictionary<OfficeColorRole, OfficeColor> {
                        [OfficeColorRole.Text] = OfficeColor.Parse("161411"),
                        [OfficeColorRole.Background] = OfficeColor.Parse("F8F5EF"),
                        [OfficeColorRole.TextMuted] = OfficeColor.Parse("253746"),
                        [OfficeColorRole.Background2] = OfficeColor.Parse("EFE8DA"),
                        [OfficeColorRole.Accent1] = OfficeColor.Parse("156082"),
                        [OfficeColorRole.Accent2] = OfficeColor.Parse("F26A3D"),
                        [OfficeColorRole.Accent3] = OfficeColor.Parse("8CB369"),
                        [OfficeColorRole.Accent4] = OfficeColor.Parse("6B6EA8"),
                        [OfficeColorRole.Accent5] = OfficeColor.Parse("D6A84F"),
                        [OfficeColorRole.Accent6] = OfficeColor.Parse("6C8EAD")
                    });
                    presentation.ThemeFontsForAllMasters(new PowerPointThemeFontSet(
                        majorLatin: "Aptos Display",
                        minorLatin: "Aptos",
                        majorEastAsian: "Yu Gothic",
                        minorEastAsian: "Yu Gothic",
                        majorComplexScript: "Arial",
                        minorComplexScript: "Arial"));

                    PowerPointSlide cover = presentation.AddSlide(PowerPointSlideLayoutType.TitleOnly);
                    cover.BackgroundColor = OfficeColor.Parse("F8F5EF");
                    cover.Transition = PowerPointSlideTransition.Morph;
                    PowerPointTextBox title = cover.AddTitle("Commercial Snapshot",                        new OfficeRect(global::OfficeIMO.OfficeLength.Centimeters(1.4),global::OfficeIMO.OfficeLength.Centimeters(1.0),                            global::OfficeIMO.OfficeLength.Centimeters(18.0),global::OfficeIMO.OfficeLength.Centimeters(1.2)));
                    title.FontSize = global::OfficeIMO.OfficeLength.Points(32);
                    title.Color = OfficeColor.Parse("161411");

                    PowerPointAutoShape hero = cover.AddRectangle(OfficeIMO.OfficeLength.Centimeters(1.4), OfficeIMO.OfficeLength.Centimeters(3.0), OfficeIMO.OfficeLength.Centimeters(16.0), OfficeIMO.OfficeLength.Centimeters(3.0), "Hero Card");
                    hero.FillColor = OfficeColor.Parse("156082");
                    hero.FillOpacity = 0.92D;
                    hero.StrokeColor = OfficeColor.Parse("156082");
                    hero.Shadow(OfficeColor.Parse("000000"), blur: OfficeIMO.OfficeLength.Points(10), distance: OfficeIMO.OfficeLength.Points(4), angleDegrees: 90, transparencyPercent: 70);

                    PowerPointTextBox insight = cover.AddTextBox("A clean, generated deck with theme colors, font scheme, background, effects, chart, and table.",                        new OfficeRect(global::OfficeIMO.OfficeLength.Centimeters(2.0),global::OfficeIMO.OfficeLength.Centimeters(3.6),                            global::OfficeIMO.OfficeLength.Centimeters(14.8),global::OfficeIMO.OfficeLength.Centimeters(1.3)));
                    insight.FontSize = global::OfficeIMO.OfficeLength.Points(18);
                    insight.Color = OfficeColor.Parse("FFFFFF");

                    PowerPointAutoShape accent = cover.AddEllipse(OfficeIMO.OfficeLength.Centimeters(17.8), OfficeIMO.OfficeLength.Centimeters(0.7), OfficeIMO.OfficeLength.Centimeters(2.5), OfficeIMO.OfficeLength.Centimeters(2.5), "Glow Accent");
                    accent.FillColor = OfficeColor.Parse("F26A3D");
                    accent.FillOpacity = 0.82D;
                    accent.StrokeColor = OfficeColor.Parse("F26A3D");
                    accent.Glow(OfficeColor.Parse("F26A3D"), radius: OfficeIMO.OfficeLength.Points(8), transparencyPercent: 30);

                    PowerPointSlide dashboard = presentation.AddSlide(PowerPointSlideLayoutType.Blank);
                    dashboard.BackgroundImage(backgroundPath);
                    dashboard.Transition = PowerPointSlideTransition.Fade;

                    PowerPointAutoShape panel = dashboard.AddRectangle(OfficeIMO.OfficeLength.Centimeters(0.9), OfficeIMO.OfficeLength.Centimeters(0.7), OfficeIMO.OfficeLength.Centimeters(24.0), OfficeIMO.OfficeLength.Centimeters(12.0), "Dashboard Surface");
                    panel.FillColor = OfficeColor.Parse("F8F5EF");
                    panel.FillOpacity = 0.97D;
                    panel.StrokeColor = OfficeColor.Parse("EFE8DA");
                    panel.SoftEdges(OfficeIMO.OfficeLength.Points(1.5));

                    PowerPointChartData data = new(
                        new[] { "Jan", "Feb", "Mar", "Apr" },
                        new[] {
                            new PowerPointChartSeries("Revenue", new[] { 12d, 18d, 21d, 28d }),
                            new PowerPointChartSeries("Profit", new[] { 4d, 7d, 9d, 13d })
                        });
                    PowerPointChart chart = dashboard.AddLineChartCm(data, 1.4, 1.3, 14.5, 7.0);
                    chart.Title("Momentum Over Time");
                    chart.Legend(OfficeChartLegendPosition.Bottom);
                    chart.ChartAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("EFE8DA"));
                    chart.PlotAreaStyle(fillColor: OfficeColor.Parse("FFFFFF"), lineColor: OfficeColor.Parse("FFFFFF"));
                    chart.SetSeriesLineColor("Revenue", OfficeColor.Parse("156082"), width: OfficeLength.Points(2.5));
                    chart.SetSeriesLineColor("Profit", OfficeColor.Parse("F26A3D"), width: OfficeLength.Points(2.5));
                    chart.ValueAxisGridlines(showMajor: true, lineColor: OfficeColor.Parse("D8D5CC"), lineWidth: OfficeLength.Points(0.75));

                    PowerPointTable table = dashboard.AddTable(rows: 3,columns: 2,                        styleName: presentation.TableStyles.First().Name,left: global::OfficeIMO.OfficeLength.Centimeters(16.8),top: global::OfficeIMO.OfficeLength.Centimeters(1.5),width: global::OfficeIMO.OfficeLength.Centimeters(7.0),height: global::OfficeIMO.OfficeLength.Centimeters(3.8),                        firstRow: true,bandedRows: true);
                    table.GetCell(0, 0).Text = "Metric";
                    table.GetCell(0, 1).Text = "Value";
                    table.GetCell(1, 0).Text = "Revenue";
                    table.GetCell(1, 1).Text = "28";
                    table.GetCell(2, 0).Text = "Profit";
                    table.GetCell(2, 1).Text = "13";

                    PowerPointAutoShape callout = dashboard.AddRectangle(OfficeIMO.OfficeLength.Centimeters(16.8), OfficeIMO.OfficeLength.Centimeters(6.1), OfficeIMO.OfficeLength.Centimeters(7.0), OfficeIMO.OfficeLength.Centimeters(3.1), "Observation Card");
                    callout.FillColor = OfficeColor.Parse("EFE8DA");
                    callout.FillOpacity = 1D;
                    callout.StrokeColor = OfficeColor.Parse("6B6EA8");
                    callout.StrokeWidth = global::OfficeIMO.OfficeLength.Points(1.2);
                    callout.Reflection(blur: OfficeIMO.OfficeLength.Points(2), distance: OfficeIMO.OfficeLength.Points(1), startOpacityPercent: 20, endOpacityPercent: 0);

                    PowerPointTextBox calloutText = dashboard.AddTextBox("Observation\nThe revenue trend stays healthy through Q2.",                        new OfficeRect(global::OfficeIMO.OfficeLength.Centimeters(17.3),global::OfficeIMO.OfficeLength.Centimeters(6.5),                            global::OfficeIMO.OfficeLength.Centimeters(6.0),global::OfficeIMO.OfficeLength.Centimeters(2.2)));
                    calloutText.FontSize = global::OfficeIMO.OfficeLength.Points(16);
                    calloutText.Color = OfficeColor.Parse("161411");

                    dashboard.Notes.Text = "Modern deck smoke test validates theme, background, effects, chart and table.";
                    presentation.Save();
                    var packageErrors = presentation.ValidateWithSchema().ToList();
                    Assert.True(packageErrors.Count == 0, FormatValidationErrors(packageErrors));
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
                    var errors = validator.Validate(document).ToList();
                    Assert.True(errors.Count == 0, FormatValidationErrors(errors));

                    PresentationPart part = document.PresentationPart!;
                    Assert.Contains(part.SlideParts, slidePart => slidePart.ImageParts.Any());
                    Assert.Contains(part.SlideParts, slidePart => slidePart.ChartParts.Any());
                    Assert.Contains(part.SlideMasterParts, master =>
                        master.ThemePart?.Theme?.Name?.Value == "OfficeIMO Modern Smoke");
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
                if (File.Exists(backgroundPath)) {
                    File.Delete(backgroundPath);
                }
            }
        }

        private static string CreateTempFilePath(string extension) {
            string path = Path.GetTempFileName();
            File.Delete(path);
            return Path.ChangeExtension(path, extension);
        }
    }
}
