using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests {
    public class VisioTextStyleTests {
        [Fact]
        public void VisioLoadBoundsUntrustedFontFamilyNamesBeforeRendering() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            document.AddPage("Fonts")
                .AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, VisioMeasurementUnit.Inches)), "Bounded font")
                .ApplyTextStyle(new VisioTextStyle { FontFamily = new string('F', 10_000), FontSize = OfficeLength.Points(12) });
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioShape shape = Assert.Single(loaded.Pages[0].Shapes);

            Assert.Equal(256, shape.TextStyle!.FontFamily!.Length);
            string svg = loaded.Pages[0].ToSvgText();
            Assert.True(svg.Length < 100_000, $"Expected bounded SVG output but got {svg.Length} characters.");
        }

        [Fact]
        public void VisioTextStyleWritesCharacterParagraphAndTextBlockCells() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Text");
            page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), "Styled text")
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Aptos",
                    Color = Color.FromRgb(0x33, 0x66, 0x99),
                    FontSize = OfficeLength.Points(13.5),
                    Bold = true,
                    Italic = true,
                    Underline = false,
                    HorizontalAlignment = OfficeAlignment.Center,
                    VerticalAlignment = OfficeTextVerticalAlignment.Center,
                    LeftMargin = OfficeLength.Inches(0.08),
                    RightMargin = OfficeLength.Inches(0.09),
                    TopMargin = OfficeLength.Inches(0.1),
                    BottomMargin = OfficeLength.Inches(0.11),
                    BackgroundColor = Color.LightYellow,
                    BackgroundTransparency = 15,
                    TextPinX = OfficeLength.Inches(1.25),
                    TextPinY = OfficeLength.Inches(-0.25),
                    TextWidth = OfficeLength.Inches(2.4),
                    TextHeight = OfficeLength.Inches(0.45),
                    TextLocPinX = OfficeLength.Inches(1.2),
                    TextLocPinY = OfficeLength.Inches(0.225),
                    TextAngle = 0.25
                });

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement faceName = Assert.Single(PackageEntries.ReadXml(filePath, "visio/document.xml")
                .Descendants(ns + "FaceName"), element => (string?)element.Attribute("NameU") == "Aptos");
            Assert.Null(faceName.Attribute("ID"));
            Assert.Null(faceName.Attribute("Name"));

            XElement shape = FindShape(PackageEntries.ReadXml(filePath, "visio/pages/page1.xml"), ns, "Styled text");

            Assert.Equal("0.08", Cell(shape, ns, "LeftMargin").Attribute("V")?.Value);
            Assert.Equal("0.09", Cell(shape, ns, "RightMargin").Attribute("V")?.Value);
            Assert.Equal("0.1", Cell(shape, ns, "TopMargin").Attribute("V")?.Value);
            Assert.Equal("0.11", Cell(shape, ns, "BottomMargin").Attribute("V")?.Value);
            Assert.Equal("1", Cell(shape, ns, "VerticalAlign").Attribute("V")?.Value);
            Assert.Equal("#FFFFE0", Cell(shape, ns, "TextBkgnd").Attribute("V")?.Value);
            Assert.Equal("RGB(255,255,224)+1", Cell(shape, ns, "TextBkgnd").Attribute("F")?.Value);
            Assert.Equal("0.15", Cell(shape, ns, "TextBkgndTrans").Attribute("V")?.Value);
            Assert.Equal("1.25", Cell(shape, ns, "TxtPinX").Attribute("V")?.Value);
            Assert.Equal("-0.25", Cell(shape, ns, "TxtPinY").Attribute("V")?.Value);
            Assert.Equal("2.4", Cell(shape, ns, "TxtWidth").Attribute("V")?.Value);
            Assert.Equal("0.45", Cell(shape, ns, "TxtHeight").Attribute("V")?.Value);
            Assert.Equal("1.2", Cell(shape, ns, "TxtLocPinX").Attribute("V")?.Value);
            Assert.Equal("0.225", Cell(shape, ns, "TxtLocPinY").Attribute("V")?.Value);
            Assert.Equal("0.25", Cell(shape, ns, "TxtAngle").Attribute("V")?.Value);

            XElement charSection = SingleSection(shape, ns, "Character");
            XElement charRow = Assert.Single(charSection.Elements(ns + "Row"));
            Assert.Equal("Aptos", Cell(charRow, ns, "Font").Attribute("V")?.Value);
            Assert.Equal("#336699", Cell(charRow, ns, "Color").Attribute("V")?.Value);
            Assert.Equal("0.1875", Cell(charRow, ns, "Size").Attribute("V")?.Value);
            Assert.Equal("PT", Cell(charRow, ns, "Size").Attribute("U")?.Value);
            Assert.Equal("3", Cell(charRow, ns, "Style").Attribute("V")?.Value);

            XElement paraSection = SingleSection(shape, ns, "Paragraph");
            XElement paraRow = Assert.Single(paraSection.Elements(ns + "Row"));
            Assert.Equal("1", Cell(paraRow, ns, "HorzAlign").Attribute("V")?.Value);
        }

        [Fact]
        public void VisioTextStyleRoundTripsWithoutDuplicatingModeledSections() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("RoundTrip");
            page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), "Round tripped")
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Consolas",
                    Color = Color.Crimson,
                    FontSize = OfficeLength.Points(12),
                    Bold = true,
                    HorizontalAlignment = OfficeAlignment.Right,
                    VerticalAlignment = OfficeTextVerticalAlignment.Bottom,
                    LeftMargin = OfficeLength.Inches(0.12),
                    BackgroundColor = Color.LightCyan,
                    BackgroundTransparency = 25,
                    TextPinX = OfficeLength.Inches(1.2),
                    TextPinY = OfficeLength.Inches(-0.2),
                    TextWidth = OfficeLength.Inches(2.1),
                    TextHeight = OfficeLength.Inches(0.5),
                    TextLocPinX = OfficeLength.Inches(1.05),
                    TextLocPinY = OfficeLength.Inches(0.25),
                    TextAngle = 0.15
                });
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioShape loadedShape = Assert.Single(loaded.Pages[0].Shapes, shape => shape.Text == "Round tripped");

            Assert.NotNull(loadedShape.TextStyle);
            Assert.Equal("Consolas", loadedShape.TextStyle!.FontFamily);
            Assert.Equal(Color.Crimson, loadedShape.TextStyle.Color);
            Assert.Equal(12, loadedShape.TextStyle.FontSize?.ToPoints());
            Assert.True(loadedShape.TextStyle.Bold);
            Assert.False(loadedShape.TextStyle.Italic);
            Assert.False(loadedShape.TextStyle.Underline);
            Assert.Equal(OfficeAlignment.Right, loadedShape.TextStyle.HorizontalAlignment);
            Assert.Equal(OfficeTextVerticalAlignment.Bottom, loadedShape.TextStyle.VerticalAlignment);
            Assert.Equal(0.12, loadedShape.TextStyle.LeftMargin?.ToInches());
            Assert.Equal(Color.LightCyan, loadedShape.TextStyle.BackgroundColor);
            Assert.Equal(25, loadedShape.TextStyle.BackgroundTransparency);
            Assert.Equal(1.2, loadedShape.TextStyle.TextPinX?.ToInches());
            Assert.Equal(-0.2, loadedShape.TextStyle.TextPinY?.ToInches());
            Assert.Equal(2.1, loadedShape.TextStyle.TextWidth?.ToInches());
            Assert.Equal(0.5, loadedShape.TextStyle.TextHeight?.ToInches());
            Assert.Equal(1.05, loadedShape.TextStyle.TextLocPinX?.ToInches());
            Assert.Equal(0.25, loadedShape.TextStyle.TextLocPinY?.ToInches());
            Assert.Equal(0.15, loadedShape.TextStyle.TextAngle);

            string savedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            loaded.Save(savedPath);

            Assert.Empty(VisioValidator.Validate(savedPath));
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement savedShape = FindShape(PackageEntries.ReadXml(savedPath, "visio/pages/page1.xml"), ns, "Round tripped");
            Assert.Single(savedShape.Elements(ns + "Section"), section => (string?)section.Attribute("N") == "Character");
            Assert.Single(savedShape.Elements(ns + "Section"), section => (string?)section.Attribute("N") == "Paragraph");
            Assert.Single(PackageEntries.ReadXml(savedPath, "visio/document.xml")
                .Descendants(ns + "FaceName"), element => (string?)element.Attribute("NameU") == "Consolas");
        }

        [Fact]
        public void VisioNativeTextDecorationsBaselineCapitalizationAndCasingRoundTrip() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioShape shape = document.AddPage("NativeText")
                .AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, VisioMeasurementUnit.Inches)), "Mixed Case")
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Aptos",
                    FontSize = OfficeLength.Points(14),
                    Bold = true,
                    Italic = true,
                    UnderlineStyle = OfficeTextDecorationStyle.Double,
                    StrikethroughStyle = OfficeTextDecorationStyle.Double,
                    SmallCaps = true,
                    Capitalization = VisioTextCapitalization.AllCaps,
                    Baseline = OfficeTextBaseline.Superscript
                });
            shape.TransformTextCase(OfficeTextCase.ToggleCase, System.Globalization.CultureInfo.InvariantCulture);
            document.Save();

            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement savedShape = FindShape(PackageEntries.ReadXml(filePath, "visio/pages/page1.xml"), ns, "mIXED cASE");
            XElement row = Assert.Single(SingleSection(savedShape, ns, "Character").Elements(ns + "Row"));
            Assert.Equal("11", Cell(row, ns, "Style").Attribute("V")?.Value);
            Assert.Equal("1", Cell(row, ns, "DblUnderline").Attribute("V")?.Value);
            Assert.Equal("0", Cell(row, ns, "Strikethru").Attribute("V")?.Value);
            Assert.Equal("1", Cell(row, ns, "DoubleStrikethrough").Attribute("V")?.Value);
            Assert.Equal("1", Cell(row, ns, "Case").Attribute("V")?.Value);
            Assert.Equal("1", Cell(row, ns, "Pos").Attribute("V")?.Value);

            VisioShape loaded = Assert.Single(VisioDocument.Load(filePath).Pages[0].Shapes);
            Assert.Equal("mIXED cASE", loaded.Text);
            Assert.Equal(OfficeTextDecorationStyle.Double, loaded.TextStyle!.UnderlineStyle);
            Assert.Equal(OfficeTextDecorationStyle.Double, loaded.TextStyle.StrikethroughStyle);
            Assert.True(loaded.TextStyle.SmallCaps);
            Assert.Equal(VisioTextCapitalization.AllCaps, loaded.TextStyle.Capitalization);
            Assert.Equal(OfficeTextBaseline.Superscript, loaded.TextStyle.Baseline);

            string svg = document.Pages[0].ToSvgText();
            Assert.Contains("text-decoration=\"underline line-through\"", svg, StringComparison.Ordinal);
            Assert.Contains("text-decoration-style=\"double\"", svg, StringComparison.Ordinal);
            Assert.Contains("font-variant=\"small-caps\"", svg, StringComparison.Ordinal);
        }

        [Fact]
        public void VisioInitialCapsPreservesExistingMixedCaseInRenderedOutputs() {
            using var stream = new MemoryStream();
            VisioDocument document = VisioDocument.Create(stream);
            document.AddPage("InitialCaps").Size(OfficeLength.Inches(4), OfficeLength.Inches(2))
                .AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), "iPhone PRO")
                .ApplyTextStyle(new VisioTextStyle {
                    Capitalization = VisioTextCapitalization.InitialCaps
                });

            string svg = document.Pages[0].ToSvgText();
            OfficeImageExportResult png = document.Pages[0].ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png });

            Assert.Contains(">IPhone PRO<", svg, StringComparison.Ordinal);
            Assert.DoesNotContain("Iphone Pro", svg, StringComparison.Ordinal);
            Assert.True(png.Bytes.Length > 32);
        }

        [Fact]
        public void VisioSuperscriptFitsSvgUsingItsEffectiveRenderedSize() {
            VisioDocument document = VisioDocument.Create(new MemoryStream());
            document.AddPage("ScriptFit").Size(OfficeLength.Inches(2), OfficeLength.Inches(1))
                .AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.25, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.6, VisioMeasurementUnit.Inches)), "WWWW")
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Aptos",
                    FontSize = OfficeLength.Points(24),
                    Baseline = OfficeTextBaseline.Superscript,
                    TextWidth = OfficeLength.Inches(1.25),
                    TextHeight = OfficeLength.Inches(0.6)
                });

            XDocument svg = XDocument.Parse(document.Pages[0].ToSvgText());
            XElement text = Assert.Single(svg.Descendants(), element => element.Name.LocalName == "text" && element.Value == "WWWW");
            double renderedSize = double.Parse(text.Attribute("font-size")!.Value, System.Globalization.CultureInfo.InvariantCulture);

            Assert.InRange(renderedSize, 20.7D, 20.9D);
        }

        [Theory]
        [InlineData(OfficeImageExportFormat.Png)]
        [InlineData(OfficeImageExportFormat.Svg)]
        [InlineData(OfficeImageExportFormat.Jpeg)]
        [InlineData(OfficeImageExportFormat.Tiff)]
        [InlineData(OfficeImageExportFormat.Webp)]
        public void NativeTypographyExportsThroughEverySharedImageFormat(OfficeImageExportFormat format) {
            VisioDocument document = VisioDocument.Create(new MemoryStream());
            document.AddPage("Typography").Size(OfficeLength.Inches(3), OfficeLength.Inches(1.5))
                .AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.75, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.8, VisioMeasurementUnit.Inches)), "Styled")
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Aptos",
                    FontSize = OfficeLength.Points(14),
                    Color = Color.FromRgb(0x33, 0x66, 0x99),
                    Bold = true,
                    Italic = true,
                    UnderlineStyle = OfficeTextDecorationStyle.Double,
                    StrikethroughStyle = OfficeTextDecorationStyle.Single,
                    Baseline = OfficeTextBaseline.Superscript
                });

            OfficeImageExportResult result = Assert.Single(document.ToImages(new VisioImageExportOptions { Format = format }));

            Assert.Equal(format, result.Format);
            Assert.True(result.Bytes.Length > 32);
            if (format == OfficeImageExportFormat.Svg) {
                string svg = System.Text.Encoding.UTF8.GetString(result.Bytes);
                Assert.Contains("Styled", svg, StringComparison.Ordinal);
                Assert.Contains("font-style=\"italic\"", svg, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("text-decoration=\"line-through\"", svg, StringComparison.OrdinalIgnoreCase);
                Assert.Contains("<tspan text-decoration=\"underline\" text-decoration-style=\"double\"", svg, StringComparison.OrdinalIgnoreCase);
            }
        }

        [Fact]
        public void ConnectorLabelTextStyleWritesCharacterParagraphAndTextBlockCells() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("ConnectorText");
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Target");
            page.AddConnector(source, target, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3.25), OfficeLength.Inches(4.45), width: OfficeLength.Inches(1.4), height: OfficeLength.Inches(0.35))
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Aptos",
                    Color = Color.DodgerBlue,
                    FontSize = OfficeLength.Points(9.5),
                    Bold = true,
                    Underline = true,
                    HorizontalAlignment = OfficeAlignment.Center,
                    VerticalAlignment = OfficeTextVerticalAlignment.Center,
                    LeftMargin = OfficeLength.Inches(0.03),
                    RightMargin = OfficeLength.Inches(0.04),
                    TopMargin = OfficeLength.Inches(0.05),
                    BottomMargin = OfficeLength.Inches(0.06),
                    BackgroundColor = Color.White,
                    BackgroundTransparency = 0,
                    TextPinX = OfficeLength.Inches(9)
                })
                .Label = "Approved";

            document.Save();

            Assert.Empty(VisioValidator.Validate(filePath));
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement connector = FindShape(PackageEntries.ReadXml(filePath, "visio/pages/page1.xml"), ns, "Approved");

            Assert.Equal("0.03", Cell(connector, ns, "LeftMargin").Attribute("V")?.Value);
            Assert.Equal("0.04", Cell(connector, ns, "RightMargin").Attribute("V")?.Value);
            Assert.Equal("0.05", Cell(connector, ns, "TopMargin").Attribute("V")?.Value);
            Assert.Equal("0.06", Cell(connector, ns, "BottomMargin").Attribute("V")?.Value);
            Assert.Equal("1", Cell(connector, ns, "VerticalAlign").Attribute("V")?.Value);
            Assert.Equal("#FFFFFF", Cell(connector, ns, "TextBkgnd").Attribute("V")?.Value);
            Assert.Equal("RGB(255,255,255)+1", Cell(connector, ns, "TextBkgnd").Attribute("F")?.Value);
            Assert.Equal("0", Cell(connector, ns, "TextBkgndTrans").Attribute("V")?.Value);
            double ReadCell(string name) => double.Parse(Cell(connector, ns, name).Attribute("V")!.Value, System.Globalization.CultureInfo.InvariantCulture);
            var frame = new VisioShape("label-frame") { PinX = OfficeLength.Inches(ReadCell("PinX")), PinY = OfficeLength.Inches(ReadCell("PinY")), LocPinX = OfficeLength.Inches(ReadCell("LocPinX")), LocPinY = OfficeLength.Inches(ReadCell("LocPinY")), Angle = ReadCell("Angle") };
            var point = frame.GetAbsolutePointInches(ReadCell("TxtPinX"), ReadCell("TxtPinY"));
            Assert.Equal(3.25, point.X, 8); Assert.Equal(4.45, point.Y, 8);
            Assert.Equal("1.4", Cell(connector, ns, "TxtWidth").Attribute("V")?.Value);
            Assert.Equal("0.35", Cell(connector, ns, "TxtHeight").Attribute("V")?.Value);

            XElement charSection = SingleSection(connector, ns, "Character");
            XElement charRow = Assert.Single(charSection.Elements(ns + "Row"));
            Assert.Equal("Aptos", Cell(charRow, ns, "Font").Attribute("V")?.Value);
            Assert.Equal("#1E90FF", Cell(charRow, ns, "Color").Attribute("V")?.Value);
            Assert.Equal("0.131944444444444", Cell(charRow, ns, "Size").Attribute("V")?.Value);
            Assert.Equal("PT", Cell(charRow, ns, "Size").Attribute("U")?.Value);
            Assert.Equal("5", Cell(charRow, ns, "Style").Attribute("V")?.Value);

            XElement paraSection = SingleSection(connector, ns, "Paragraph");
            XElement paraRow = Assert.Single(paraSection.Elements(ns + "Row"));
            Assert.Equal("1", Cell(paraRow, ns, "HorzAlign").Attribute("V")?.Value);
            Assert.Single(PackageEntries.ReadXml(filePath, "visio/document.xml")
                .Descendants(ns + "FaceName"), element => (string?)element.Attribute("NameU") == "Aptos");
        }

        [Fact]
        public void ConnectorLabelTextStyleRoundTripsWithoutDuplicatingModeledSections() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("ConnectorRoundTrip");
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Target");
            page.AddConnector(source, target, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(OfficeLength.Inches(3.25), OfficeLength.Inches(4.45), width: OfficeLength.Inches(1.4), height: OfficeLength.Inches(0.35))
                .ApplyTextStyle(new VisioTextStyle {
                    FontFamily = "Consolas",
                    Color = Color.Crimson,
                    FontSize = OfficeLength.Points(10),
                    Italic = true,
                    HorizontalAlignment = OfficeAlignment.Right,
                    VerticalAlignment = OfficeTextVerticalAlignment.Bottom,
                    LeftMargin = OfficeLength.Inches(0.07),
                    BackgroundColor = Color.LightCyan,
                    BackgroundTransparency = 35
                })
                .Label = "Denied";
            document.Save();

            VisioDocument loaded = VisioDocument.Load(filePath);
            VisioConnector loadedConnector = Assert.Single(loaded.Pages[0].Connectors);

            Assert.NotNull(loadedConnector.TextStyle);
            Assert.Equal("Consolas", loadedConnector.TextStyle!.FontFamily);
            Assert.Equal(Color.Crimson, loadedConnector.TextStyle.Color);
            Assert.Equal(10, loadedConnector.TextStyle.FontSize?.ToPoints());
            Assert.False(loadedConnector.TextStyle.Bold);
            Assert.True(loadedConnector.TextStyle.Italic);
            Assert.False(loadedConnector.TextStyle.Underline);
            Assert.Equal(OfficeAlignment.Right, loadedConnector.TextStyle.HorizontalAlignment);
            Assert.Equal(OfficeTextVerticalAlignment.Bottom, loadedConnector.TextStyle.VerticalAlignment);
            Assert.Equal(0.07, loadedConnector.TextStyle.LeftMargin?.ToInches());
            Assert.Equal(Color.LightCyan, loadedConnector.TextStyle.BackgroundColor);
            Assert.Equal(35, loadedConnector.TextStyle.BackgroundTransparency);
            Assert.Equal(3.25, loadedConnector.LabelPlacement!.AbsolutePinX);
            Assert.Equal(4.45, loadedConnector.LabelPlacement!.AbsolutePinY);

            string savedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            loaded.Save(savedPath);

            Assert.Empty(VisioValidator.Validate(savedPath));
            XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement savedConnector = FindShape(PackageEntries.ReadXml(savedPath, "visio/pages/page1.xml"), ns, "Denied");
            Assert.Single(savedConnector.Elements(ns + "Section"), section => (string?)section.Attribute("N") == "Character");
            Assert.Single(savedConnector.Elements(ns + "Section"), section => (string?)section.Attribute("N") == "Paragraph");
            Assert.Single(PackageEntries.ReadXml(savedPath, "visio/document.xml")
                .Descendants(ns + "FaceName"), element => (string?)element.Attribute("NameU") == "Consolas");
        }

        [Fact]
        public void NativeComplexConnectorCharSectionsArePreservedWithoutModeledDuplicates() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("NativeConnector");
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Source");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Target");
            page.AddConnector(source, target, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left).Label = "Native connector text";
            document.Save();

            RewritePage(filePath, pageXml => {
                XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
                XElement connector = FindShape(pageXml, ns, "Native connector text");
                connector.Elements(ns + "Section").Where(section => (string?)section.Attribute("N") == "Char").Remove();
                connector.Add(new XElement(ns + "Section",
                    new XAttribute("N", "Char"),
                    new XElement(ns + "Row",
                        new XAttribute("IX", "0"),
                        new XElement(ns + "Cell", new XAttribute("N", "Color"), new XAttribute("V", "#112233")),
                        new XElement(ns + "Cell", new XAttribute("N", "Overline"), new XAttribute("V", "1")))));
            });

            VisioDocument loaded = VisioDocument.Load(filePath);
            string savedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            loaded.Save(savedPath);

            XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement savedConnector = FindShape(PackageEntries.ReadXml(savedPath, "visio/pages/page1.xml"), v, "Native connector text");
            XElement charSection = Assert.Single(savedConnector.Elements(v + "Section"), section => (string?)section.Attribute("N") == "Char");
            XElement row = Assert.Single(charSection.Elements(v + "Row"));
            Assert.Equal("#112233", Cell(row, v, "Color").Attribute("V")?.Value);
            Assert.Equal("1", Cell(row, v, "Overline").Attribute("V")?.Value);
            Assert.Empty(VisioValidator.Validate(savedPath));
        }

        [Fact]
        public void NativeComplexCharSectionsArePreservedWithoutModeledDuplicates() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Native");
            page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.1, page.DefaultUnit)), "Native rich text");
            document.Save();

            RewritePage(filePath, pageXml => {
                XNamespace ns = "http://schemas.microsoft.com/office/visio/2012/main";
                XElement shape = FindShape(pageXml, ns, "Native rich text");
                shape.Elements(ns + "Section").Where(section => (string?)section.Attribute("N") == "Char").Remove();
                shape.Add(new XElement(ns + "Section",
                    new XAttribute("N", "Char"),
                    new XElement(ns + "Row",
                        new XAttribute("IX", "0"),
                        new XElement(ns + "Cell", new XAttribute("N", "Color"), new XAttribute("V", "#112233")),
                        new XElement(ns + "Cell", new XAttribute("N", "Overline"), new XAttribute("V", "1")))));
            });

            VisioDocument loaded = VisioDocument.Load(filePath);
            string savedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx");
            loaded.Save(savedPath);

            XNamespace v = "http://schemas.microsoft.com/office/visio/2012/main";
            XElement savedShape = FindShape(PackageEntries.ReadXml(savedPath, "visio/pages/page1.xml"), v, "Native rich text");
            XElement charSection = Assert.Single(savedShape.Elements(v + "Section"), section => (string?)section.Attribute("N") == "Char");
            XElement row = Assert.Single(charSection.Elements(v + "Row"));
            Assert.Equal("#112233", Cell(row, v, "Color").Attribute("V")?.Value);
            Assert.Equal("1", Cell(row, v, "Overline").Attribute("V")?.Value);
            Assert.Empty(VisioValidator.Validate(savedPath));
        }

        [Fact]
        public void ApplyTextStyleSelectionUsesDetachedCopies() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("Selection");
            VisioShape first = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "One");
            VisioShape second = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), "Two");
            VisioTextStyle style = new() {
                FontSize = OfficeLength.Points(11),
                Bold = true,
                HorizontalAlignment = OfficeAlignment.Justify
            };

            page.SelectShapes(_ => true).ApplyTextStyle(style);
            style.FontSize = OfficeLength.Points(20);
            first.TextStyle!.Bold = false;

            Assert.NotSame(style, first.TextStyle);
            Assert.NotSame(first.TextStyle, second.TextStyle);
            Assert.Equal(11, first.TextStyle.FontSize?.ToPoints());
            Assert.Equal(11, second.TextStyle!.FontSize?.ToPoints());
            Assert.False(first.TextStyle.Bold);
            Assert.True(second.TextStyle.Bold);
            Assert.Equal(OfficeAlignment.Justify, second.TextStyle.HorizontalAlignment);
        }

        [Fact]
        public void ApplyTextStyleConnectorSelectionUsesDetachedCopies() {
            VisioDocument document = VisioDocument.Create(Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".vsdx"));
            VisioPage page = document.AddPage("ConnectorSelection");
            VisioShape source = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Source");
            VisioShape middle = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(3, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Middle");
            VisioShape target = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(4, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1.5, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0.7, page.DefaultUnit)), "Target");
            VisioConnector first = page.AddConnector(source, middle, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left);
            VisioConnector second = page.AddConnector(middle, target, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left);
            VisioTextStyle style = new() {
                FontSize = OfficeLength.Points(8),
                Bold = true,
                HorizontalAlignment = OfficeAlignment.Center
            };

            new VisioConnectorSelection(new[] { first, second }).ApplyTextStyle(style);
            style.FontSize = OfficeLength.Points(20);
            first.TextStyle!.Bold = false;

            Assert.NotSame(style, first.TextStyle);
            Assert.NotSame(first.TextStyle, second.TextStyle);
            Assert.Equal(8, first.TextStyle.FontSize?.ToPoints());
            Assert.Equal(8, second.TextStyle!.FontSize?.ToPoints());
            Assert.False(first.TextStyle.Bold);
            Assert.True(second.TextStyle.Bold);
            Assert.Equal(OfficeAlignment.Center, second.TextStyle.HorizontalAlignment);
        }

        [Fact]
        public void VisioTextStyleRejectsUnsupportedOrUndefinedNativeFormatting() {
            Assert.Throws<ArgumentOutOfRangeException>(() => new VisioTextStyle {
                UnderlineStyle = OfficeTextDecorationStyle.Wavy
            });
            Assert.Throws<ArgumentOutOfRangeException>(() => new VisioTextStyle {
                Baseline = (OfficeTextBaseline)99
            });
            Assert.Throws<ArgumentOutOfRangeException>(() => new VisioTextStyle {
                Capitalization = (VisioTextCapitalization)99
            });
        }

        private static void RewritePage(string vsdxPath, Action<XDocument> transform) =>
            PackageEntries.RewriteXml(vsdxPath, "visio/pages/page1.xml", root => transform(root.Document!));

        private static XElement FindShape(XDocument pageXml, XNamespace ns, string text) {
            return pageXml.Descendants(ns + "Shape")
                .Single(shape => string.Equals(shape.Element(ns + "Text")?.Value, text, StringComparison.Ordinal));
        }

        private static XElement SingleSection(XElement shape, XNamespace ns, string name) {
            return shape.Elements(ns + "Section")
                .Single(section => string.Equals(section.Attribute("N")?.Value, name, StringComparison.Ordinal));
        }

        private static XElement Cell(XElement parent, XNamespace ns, string name) {
            return parent.Elements(ns + "Cell")
                .Single(cell => string.Equals(cell.Attribute("N")?.Value, name, StringComparison.Ordinal));
        }
    }
}
