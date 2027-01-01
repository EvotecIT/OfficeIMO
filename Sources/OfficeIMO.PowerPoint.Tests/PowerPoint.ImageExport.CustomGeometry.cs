using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Text;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Fact]
        public void PowerPointSlide_AuthorsSharedCustomGeometryThroughPublicApi() {
            OfficeShape sharedPath = OfficeShape.Path(
                OfficePathCommand.MoveTo(0, 50),
                OfficePathCommand.QuadraticBezierTo(25, 0, 50, 25),
                OfficePathCommand.CubicBezierTo(70, 45, 82, 100, 100, 50),
                OfficePathCommand.LineTo(76, 100),
                OfficePathCommand.LineTo(24, 100),
                OfficePathCommand.Close());
            sharedPath.FillColor = OfficeColor.FromRgb(14, 165, 233);
            sharedPath.FillRule = OfficeFillRule.NonZero;
            sharedPath.StrokeColor = OfficeColor.FromRgb(12, 74, 110);
            sharedPath.StrokeWidth = 2.25D;

            using var stream = new System.IO.MemoryStream();
            using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
                presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(140));
                PowerPointAutoShape shape = presentation.AddSlide().AddCustomGeometry(
                    sharedPath, OfficeIMO.OfficeLength.Points(30), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(100), "Shared freeform");
                Assert.Equal("Shared freeform", shape.Name);
                Assert.Null(shape.ShapeType);
                Assert.Equal(OfficeColor.Parse("0EA5E9"), shape.FillColor);
                Assert.Equal(OfficeColor.Parse("0C4A6E"), shape.StrokeColor);
                Assert.Equal(2.25D, shape.StrokeWidth?.ToPoints());
                // Without a text area, PowerPoint moves text in the shape to its corner.
                shape.SetCustomGeometry(shape.CustomGeometry!);
                var stored = PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties!.GetFirstChild<DocumentFormat.OpenXml.Drawing.CustomGeometry>()!;
                Assert.Equal(("0", "0", "r", "b"), (stored.Rectangle!.Left!.Value, stored.Rectangle.Top!.Value, stored.Rectangle.Right!.Value, stored.Rectangle.Bottom!.Value));
                Assert.Empty(presentation.ValidateWithSchema());
                presentation.Save();
            }

            stream.Position = 0;
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            PowerPointAutoShape authored = Assert.IsType<PowerPointAutoShape>(
                Assert.Single(reopened.Slides[0].Shapes));
            Assert.Null(authored.ShapeType);
            OfficeImageExportResult svg = reopened.Slides[0].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            OfficeImageExportResult png = reopened.Slides[0].ToImage();
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);
            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            string svgText = Encoding.UTF8.GetString(svg.Bytes);
            Assert.Contains("<path", svgText, StringComparison.Ordinal);
            Assert.Contains("#0EA5E9", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.True(CountPixelsNear(image!, OfficeColor.FromRgb(14, 165, 233)) > 100);
        }

        [Fact]
        public void PowerPointSlide_RejectsUnrepresentableStrokeWidthsBeforeMutation() {
            double[] invalidWidths = {
                -1D, double.NaN, double.PositiveInfinity, 1585D
            };
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            foreach (double width in invalidWidths) {
                OfficeShape path = OfficeShape.Path(
                    OfficePathCommand.MoveTo(0, 0),
                    OfficePathCommand.LineTo(100, 100));
                path.StrokeColor = OfficeColor.FromRgb(37, 99, 235);
                path.StrokeWidth = width;

                Assert.Throws<ArgumentOutOfRangeException>(() =>
                    slide.AddCustomGeometry(path,
                        OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));
                Assert.Empty(slide.Shapes);
            }
        }

        [Fact]
        public void PowerPointSlide_RejectsCustomGeometryGradientsBeforeMutation() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            OfficeShape fillGradient = OfficeShape.Polygon(
                new OfficePoint(0, 0), new OfficePoint(100, 0),
                new OfficePoint(50, 100));
            fillGradient.FillColor = OfficeColor.FromRgb(37, 99, 235);
            fillGradient.FillGradient = OfficeLinearGradient.Horizontal(
                OfficeColor.FromRgb(37, 99, 235),
                OfficeColor.FromRgb(14, 165, 233));
            Assert.Throws<NotSupportedException>(() =>
                slide.AddCustomGeometry(fillGradient,
                    OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));

            OfficeShape strokeGradient = OfficeShape.Path(
                OfficePathCommand.MoveTo(0, 0),
                OfficePathCommand.LineTo(100, 100));
            strokeGradient.StrokeRadialGradient =
                OfficeRadialGradient.Centered(
                    OfficeColor.FromRgb(37, 99, 235),
                    OfficeColor.FromRgb(14, 165, 233));
            Assert.Throws<NotSupportedException>(() =>
                slide.AddCustomGeometry(strokeGradient,
                    OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));
            Assert.Empty(slide.Shapes);
        }

        [Fact]
        public void PowerPointSlide_RejectsEveryFilledEvenOddGeometry() {
            OfficeShape geometry = OfficeShape.Path(
                OfficePathCommand.MoveTo(0, 0),
                OfficePathCommand.LineTo(100, 0),
                OfficePathCommand.LineTo(100, 100),
                OfficePathCommand.LineTo(0, 100),
                OfficePathCommand.LineTo(0, 0),
                OfficePathCommand.LineTo(100, 0),
                OfficePathCommand.LineTo(100, 100),
                OfficePathCommand.LineTo(0, 100),
                OfficePathCommand.Close());
            geometry.FillColor = OfficeColor.FromRgb(14, 165, 233);
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();

            NotSupportedException error = Assert.Throws<NotSupportedException>(() =>
                slide.AddCustomGeometry(geometry, OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));
            Assert.Contains("even-odd", error.Message,
                StringComparison.OrdinalIgnoreCase);

            OfficeShape selfIntersecting = OfficeShape.Polygon(
                new OfficePoint(0, 0),
                new OfficePoint(100, 100),
                new OfficePoint(0, 100),
                new OfficePoint(100, 0));
            selfIntersecting.FillColor = OfficeColor.FromRgb(14, 165, 233);
            Assert.Throws<NotSupportedException>(() =>
                slide.AddCustomGeometry(selfIntersecting,
                    OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));

            geometry.FillRule = OfficeFillRule.NonZero;
            Assert.NotNull(slide.AddCustomGeometry(geometry,
                OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void PowerPointSlide_BoundsEvenOddIntersectionValidationBeforeMutation() {
            OfficePoint[] points = Enumerable.Range(0, 2049)
                .Select(index => {
                    double angle = index * Math.PI * 2D / 2049D;
                    return new OfficePoint(Math.Cos(angle) * 100D,
                        Math.Sin(angle) * 100D);
                })
                .ToArray();
            OfficeShape geometry = OfficeShape.Polygon(points);
            geometry.FillRule = OfficeFillRule.EvenOdd;
            geometry.FillColor = OfficeColor.FromRgb(14, 165, 233);
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();

            NotSupportedException error = Assert.Throws<NotSupportedException>(() =>
                slide.AddCustomGeometry(geometry, OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(100)));
            Assert.Contains("even-odd", error.Message,
                StringComparison.OrdinalIgnoreCase);
            Assert.Empty(slide.Shapes);
        }

        [Fact]
        public void PowerPointSlide_AuthorsCombinedCustomGeometryStrokeOpacity() {
            OfficeShape polygon = OfficeShape.Polygon(
                new OfficePoint(0, 0),
                new OfficePoint(100, 0),
                new OfficePoint(50, 100));
            polygon.StrokeColor = OfficeColor.FromRgba(37, 99, 235, 128);
            polygon.StrokeOpacity = 0.5D;
            polygon.StrokeWidth = 3D;

            using var stream = new System.IO.MemoryStream();
            using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
                PowerPointAutoShape shape = presentation.AddSlide().AddCustomGeometry(
                    polygon, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
                Assert.Equal(0.25D, shape.StrokeOpacity!.Value, 2);
                A.Alpha alpha = PowerPointPackageFixture.ReadShapeMarkup(shape).Descendants<A.Outline>().Single()
                    .Descendants<A.Alpha>().Single();
                Assert.InRange(alpha.Val!.Value, 25097, 25099);
                presentation.Save();
            }

            stream.Position = 0;
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            PowerPointAutoShape authored = Assert.IsType<PowerPointAutoShape>(
                Assert.Single(reopened.Slides[0].Shapes));
            Assert.Equal(0.25D, authored.StrokeOpacity!.Value, 2);
        }

        [Fact]
        public void PowerPointSlide_AuthorsCompleteCustomGeometryStrokeStyle() {
            OfficeShape path = OfficeShape.Path(
                OfficePathCommand.MoveTo(0, 100),
                OfficePathCommand.LineTo(50, 0),
                OfficePathCommand.LineTo(100, 100));
            path.StrokeColor = OfficeColor.FromRgb(37, 99, 235);
            path.StrokeWidth = 2D;
            path.StrokeDashStyle = OfficeStrokeDashStyle.DashDot;
            path.StrokeLineCap = OfficeStrokeLineCap.Round;
            path.StrokeLineJoin = OfficeStrokeLineJoin.Bevel;
            path.StrokeStartMarker = new OfficeLineMarker(
                OfficeLineMarkerKind.Triangle, 9D, 12D);
            path.StrokeEndMarker = new OfficeLineMarker(
                OfficeLineMarkerKind.Diamond, 12D, 16D);

            using var stream = new System.IO.MemoryStream();
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create(stream)) {
                presentation.AddSlide().AddCustomGeometry(path,
                    OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
                var validation = presentation.ValidateWithSchema();
                Assert.True(validation.Count == 0, string.Join(
                    Environment.NewLine, validation.Select(error =>
                        error.Description + Environment.NewLine
                        + error.NodeName)));
                presentation.Save();
            }

            stream.Position = 0;
            using PowerPointDocument reopened =
                PowerPointDocument.Load(stream);
            PowerPointAutoShape authored = Assert.IsType<PowerPointAutoShape>(
                Assert.Single(reopened.Slides[0].Shapes));
            A.Outline outline = PowerPointPackageFixture.ReadShapeMarkup(authored).Descendants<A.Outline>()
                .Single();
            Assert.Equal(A.PresetLineDashValues.DashDot,
                outline.GetFirstChild<A.PresetDash>()!.Val!.Value);
            Assert.Equal(A.LineCapValues.Round, outline.CapType!.Value);
            Assert.NotNull(outline.GetFirstChild<A.LineJoinBevel>());
            A.HeadEnd head = outline.GetFirstChild<A.HeadEnd>()!;
            Assert.Equal(A.LineEndValues.Triangle, head.Type!.Value);
            Assert.Equal(A.LineEndWidthValues.Medium, head.Width!.Value);
            Assert.Equal(A.LineEndLengthValues.Medium, head.Length!.Value);
            A.TailEnd tail = outline.GetFirstChild<A.TailEnd>()!;
            Assert.Equal(A.LineEndValues.Diamond, tail.Type!.Value);
            Assert.Equal(A.LineEndWidthValues.Large, tail.Width!.Value);
            Assert.Equal(A.LineEndLengthValues.Large, tail.Length!.Value);
        }

        [Fact]
        public void PowerPointSlide_AuthorsCombinedCustomGeometryFillOpacity() {
            OfficeShape polygon = OfficeShape.Polygon(
                new OfficePoint(0, 0),
                new OfficePoint(100, 0),
                new OfficePoint(50, 100));
            polygon.FillColor = OfficeColor.FromRgba(14, 165, 233, 128);
            polygon.FillOpacity = 0.5D;

            using var stream = new System.IO.MemoryStream();
            using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
                PowerPointAutoShape shape = presentation.AddSlide().AddCustomGeometry(
                    polygon, OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
                Assert.Equal(0.25D, shape.FillOpacity!.Value, 2);
                A.Alpha alpha = PowerPointPackageFixture.ReadShapeMarkup(shape).Descendants<A.SolidFill>().First()
                    .Descendants<A.Alpha>().Single();
                Assert.InRange(alpha.Val!.Value, 25097, 25099);
                presentation.Save();
            }

            stream.Position = 0;
            using PowerPointDocument reopened = PowerPointDocument.Load(stream);
            PowerPointAutoShape authored = Assert.IsType<PowerPointAutoShape>(
                Assert.Single(reopened.Slides[0].Shapes));
            Assert.Equal(0.25D, authored.FillOpacity!.Value, 2);
        }

        [Fact]
        public void PowerPointShape_OutlineOpacityPreservesSchemeColorChoice() {
            using var stream = new System.IO.MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointAutoShape shape = presentation.AddSlide().AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            shape.StrokeColor = OfficeColor.Parse("112233");
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode solid = shape.XmlElement.Child(p, "spPr").Child(a, "ln").Child(a, "solidFill");
            solid.Child(a, "srgbClr").Remove();
            OfficeXmlNode scheme = solid.Append(solid.CreateElement(a, "schemeClr"));
            scheme.SetAttribute("val", "accent1");
            shape.OwnerPartRef.MarkEdited();

            shape.SetOutlineOpacity(0.4D);

            Assert.Equal(scheme, solid.FirstChild);
            Assert.Equal(40000, scheme.Child(a, "alpha").Int32Attribute("val"));
            Assert.Equal(0.4D, shape.StrokeOpacity!.Value, 3);
            Assert.True(solid.Child(a, "srgbClr").IsNone);

            shape.SetOutlineOpacity(null);
            Assert.Equal(scheme, solid.FirstChild);
            Assert.True(scheme.Child(a, "alpha").IsNone);
        }

        [Fact]
        public void PowerPointShape_OutlineTransparencyPreservesThemeLineReference() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.ThemeColorForAllMasters(
                OfficeColorRole.Accent2, OfficeColor.Parse("123456"));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            A.Outline themeOutline = format.LineStyleList!.Elements<A.Outline>().First();
            themeOutline.Width = 38100;
            themeOutline.CapType = A.LineCapValues.Round;
            themeOutline.RemoveAllChildren<A.PresetDash>();
            themeOutline.RemoveAllChildren<A.Round>();
            themeOutline.RemoveAllChildren<A.LineJoinBevel>();
            themeOutline.RemoveAllChildren<A.Miter>();
            A.SolidFill themeFill = themeOutline.GetFirstChild<A.SolidFill>()!;
            A.PresetDash themeDash = themeOutline.InsertAfter(
                new A.PresetDash { Val = A.PresetLineDashValues.Dash },
                themeFill)!;
            themeOutline.InsertAfter(new A.Round(), themeDash);
            var scheme = new A.SchemeColor {
                Val = A.SchemeColorValues.Accent2
            };
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(scheme) { Index = 1U },
                new A.FillReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });

            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            shape.StrokeOpacity = 0.6D;
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            A.Outline outline = openXmlShape.ShapeProperties!
                .GetFirstChild<A.Outline>()!;
            Assert.Null(outline.GetFirstChild<A.SolidFill>());
            scheme = openXmlShape.ShapeStyle!.LineReference!.GetFirstChild<A.SchemeColor>()!;
            Assert.Equal(A.SchemeColorValues.Accent2, scheme.Val!.Value);
            Assert.Equal(60000, scheme.GetFirstChild<A.Alpha>()!.Val!.Value);
            Assert.Equal(0.6D, shape.StrokeOpacity!.Value, 3);
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
            // The PDF-backed SVG may flatten strokes into paths. Preserve authoring style above,
            // then verify the effective theme stroke color and transparency in the exported pixels.
            OfficeRasterImage image = ReadSvgOutput(svg);
            Assert.True(CountPixelsNear(image, OfficeColor.FromRgb(113, 133, 154)) > 20);
        }

        [Fact]
        public void PowerPointShape_FillTransparencyPreservesSchemeColorChoice() {
            using var stream = new System.IO.MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointAutoShape shape = presentation.AddSlide().AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            shape.FillColor = OfficeColor.Parse("112233");
            const int p = OfficeXmlNamespaces.PresentationML, a = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode solid = shape.XmlElement.Child(p, "spPr").Child(a, "solidFill");
            solid.Child(a, "srgbClr").Remove();
            OfficeXmlNode scheme = solid.Append(solid.CreateElement(a, "schemeClr"));
            scheme.SetAttribute("val", "accent2");
            shape.OwnerPartRef.MarkEdited();

            shape.FillOpacity = 0.4D;

            Assert.Equal(scheme, solid.FirstChild);
            Assert.Equal(40000, scheme.Child(a, "alpha").Int32Attribute("val"));
            Assert.Equal(0.4D, shape.FillOpacity!.Value, 3);
            Assert.True(solid.Child(a, "srgbClr").IsNone);

            shape.FillOpacity = null;
            Assert.Equal(scheme, solid.FirstChild);
            Assert.True(scheme.Child(a, "alpha").IsNone);
        }

        [Fact]
        public void PowerPointShape_FillTransparencyPreservesThemeFillReference() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.ThemeColorForAllMasters(
                OfficeColorRole.Accent2, OfficeColor.Parse("123456"));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.SolidFill>();
            var scheme = new A.SchemeColor {
                Val = A.SchemeColorValues.Accent2
            };
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.FillReference(scheme) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });

            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            shape.FillOpacity = 0.6D;
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            Assert.Null(openXmlShape.ShapeProperties!
                .GetFirstChild<A.SolidFill>());
            scheme = openXmlShape.ShapeStyle!.FillReference!.GetFirstChild<A.SchemeColor>()!;
            Assert.Equal(A.SchemeColorValues.Accent2, scheme.Val!.Value);
            Assert.Equal(60000, scheme.GetFirstChild<A.Alpha>()!.Val!.Value);
            Assert.Equal(0.6D, shape.FillOpacity!.Value, 3);
        }

        [Fact]
        public void PowerPointShape_FillTransparencyMaterializesFixedThemeFill() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.SolidFill>();
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            A.FillStyleList fillStyles = format.FillStyleList!;
            fillStyles.ReplaceChild(new A.SolidFill(
                    new A.RgbColorModelHex { Val = "654321" }),
                fillStyles.ChildElements[0]);
            var referenceColor = new A.SchemeColor {
                Val = A.SchemeColorValues.Accent2
            };
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.FillReference(referenceColor) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });

            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            shape.FillOpacity = 0.6D;
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            A.SolidFill local = openXmlShape.ShapeProperties!
                .GetFirstChild<A.SolidFill>()!;
            A.RgbColorModelHex localColor = local
                .GetFirstChild<A.RgbColorModelHex>()!;
            Assert.Equal("654321", localColor.Val!.Value);
            Assert.Equal(60000, localColor.GetFirstChild<A.Alpha>()!.Val!.Value);
            Assert.Null(openXmlShape.ShapeStyle!.FillReference!.GetFirstChild<A.SchemeColor>()!.GetFirstChild<A.Alpha>());
            Assert.Equal(0.6D, shape.FillOpacity!.Value, 3);
        }

        [Fact]
        public void PowerPointShape_FillTransparencyRejectsTransformedPlaceholderThemeFill() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.ThemeColorForAllMasters(
                OfficeColorRole.Accent2, OfficeColor.Parse("123456"));
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.SolidFill>();
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            A.FillStyleList fillStyles = format.FillStyleList!;
            fillStyles.ReplaceChild(new A.SolidFill(
                    new A.SchemeColor(new A.Alpha { Val = 50000 }) {
                        Val = A.SchemeColorValues.PhColor
                    }),
                fillStyles.ChildElements[0]);
            var referenceColor = new A.SchemeColor {
                Val = A.SchemeColorValues.Accent2
            };
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.FillReference(referenceColor) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });

            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            string propertiesBefore = openXmlShape.ShapeProperties.OuterXml;
            string styleBefore = openXmlShape.ShapeStyle.OuterXml;

            Assert.Throws<NotSupportedException>(() =>
                shape.FillOpacity = 0.6D);
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            Assert.Equal(propertiesBefore,
                openXmlShape.ShapeProperties.OuterXml);
            Assert.Equal(styleBefore, openXmlShape.ShapeStyle.OuterXml);
        }

        [Fact]
        public void PowerPointShape_FillTransparencyRejectsInheritedPictureFillWithoutMutation() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.SolidFill>();
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            A.FillStyleList fillStyles = format.FillStyleList!;
            fillStyles.ReplaceChild(new A.BlipFill(new A.Blip()),
                fillStyles.ChildElements[0]);
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.FillReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent2
                }) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });
            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            string propertiesBefore = openXmlShape.ShapeProperties.OuterXml;
            string styleBefore = openXmlShape.ShapeStyle.OuterXml;

            Assert.Throws<NotSupportedException>(() =>
                shape.FillOpacity = 0.6D);
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            Assert.Equal(propertiesBefore, openXmlShape.ShapeProperties.OuterXml);
            Assert.Equal(styleBefore, openXmlShape.ShapeStyle.OuterXml);
        }

        [Fact]
        public void PowerPointShape_OutlineTransparencyMaterializesFixedThemeLine() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.Outline>();
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            A.LineStyleList lineStyles = format.LineStyleList!;
            A.Outline fixedThemeLine = new A.Outline(
                new A.SolidFill(
                    new A.RgbColorModelHex { Val = "654321" }),
                new A.PresetDash { Val = A.PresetLineDashValues.Dash }) {
                Width = 38100
            };
            lineStyles.ReplaceChild(fixedThemeLine,
                lineStyles.ChildElements[0]);
            var referenceColor = new A.SchemeColor {
                Val = A.SchemeColorValues.Accent2
            };
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(referenceColor) { Index = 1U },
                new A.FillReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });

            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            shape.StrokeOpacity = 0.6D;
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            A.Outline local = openXmlShape.ShapeProperties!
                .GetFirstChild<A.Outline>()!;
            A.RgbColorModelHex localColor = local
                .GetFirstChild<A.SolidFill>()!
                .GetFirstChild<A.RgbColorModelHex>()!;
            Assert.Equal("654321", localColor.Val!.Value);
            Assert.Equal(60000, localColor.GetFirstChild<A.Alpha>()!.Val!.Value);
            Assert.Equal(38100, local.Width!.Value);
            Assert.Equal(A.PresetLineDashValues.Dash,
                local.GetFirstChild<A.PresetDash>()!.Val!.Value);
            Assert.Null(openXmlShape.ShapeStyle!.LineReference!.GetFirstChild<A.SchemeColor>()!.GetFirstChild<A.Alpha>());
            Assert.Equal(0.6D, shape.StrokeOpacity!.Value, 3);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void PowerPointShape_OutlineTransparencyRejectsTransformedPlaceholderThemeLine() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.Outline>();
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            A.LineStyleList lineStyles = format.LineStyleList!;
            lineStyles.ReplaceChild(new A.Outline(
                    new A.SolidFill(new A.SchemeColor(
                        new A.AlphaModulation { Val = 50000 }) {
                        Val = A.SchemeColorValues.PhColor
                    })),
                lineStyles.ChildElements[0]);
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent2
                }) { Index = 1U },
                new A.FillReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });
            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            string propertiesBefore = openXmlShape.ShapeProperties.OuterXml;
            string styleBefore = openXmlShape.ShapeStyle.OuterXml;

            Assert.Throws<NotSupportedException>(() =>
                shape.StrokeOpacity = 0.6D);
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            Assert.Equal(propertiesBefore,
                openXmlShape.ShapeProperties.OuterXml);
            Assert.Equal(styleBefore, openXmlShape.ShapeStyle.OuterXml);

            // A shape of the master only changes itself, whatever the line of the theme says.
            PowerPointAutoShape masterShape = presentation.SlideMasters[0].AddShape(OfficePresetShapeType.Rectangle,
                OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(120), OfficeLength.Points(80));
            OfficeXmlNode style = masterShape.XmlElement.Child(OfficeXmlNamespaces.PresentationML, "style");
            if (style.IsNone) style = masterShape.XmlElement.AppendNew(OfficeXmlNamespaces.PresentationML, "style");
            style.RemoveChildren(OfficeXmlNamespaces.DrawingML, "lnRef");
            OfficeXmlNode reference = style.InsertBefore(style.CreateElement(OfficeXmlNamespaces.DrawingML, "lnRef"), style.FirstChild);
            reference.SetInt32Attribute("idx", 1);
            reference.AppendNew(OfficeXmlNamespaces.DrawingML, "schemeClr").SetAttribute("val", "accent2");
            masterShape.StrokeOpacity = 0.6D;
            Assert.Equal(0.6D, masterShape.StrokeOpacity!.Value, 3);
        }

        [Fact]
        public void PowerPointShape_TransparencyMaterializesMixedThemeColors() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(120), OfficeIMO.OfficeLength.Points(80));
            Shape openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            openXmlShape.ShapeProperties!.RemoveAllChildren<A.SolidFill>();
            openXmlShape.ShapeProperties.RemoveAllChildren<A.Outline>();
            var mixedGradient = new A.GradientFill(
                new A.GradientStopList(
                    new A.GradientStop(new A.SchemeColor {
                        Val = A.SchemeColorValues.PhColor
                    }) { Position = 0 },
                    new A.GradientStop(new A.RgbColorModelHex {
                        Val = "654321"
                    }) { Position = 100000 }),
                new A.LinearGradientFill { Angle = 0, Scaled = true });
            A.FormatScheme format = PowerPointPackageFixture.ReadFormatScheme(slide);
            format.FillStyleList!.ReplaceChild(mixedGradient.CloneNode(true),
                format.FillStyleList.ChildElements[0]);
            var mixedOutline = new A.Outline(mixedGradient.CloneNode(true)) {
                Width = 38100
            };
            format.LineStyleList!.ReplaceChild(mixedOutline,
                format.LineStyleList.ChildElements[0]);
            openXmlShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 1U },
                new A.FillReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent2
                }) { Index = 1U },
                new A.EffectReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
                }) { Index = 0U },
                new A.FontReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Dark1
                }) { Index = A.FontCollectionIndexValues.Minor });

            PowerPointPackageFixture.WriteShapeMarkup(shape, openXmlShape);
            PowerPointPackageFixture.WriteFormatScheme(slide, format);
            shape.FillOpacity = 0.6D;
            shape.StrokeOpacity = 0.6D;
            openXmlShape = PowerPointPackageFixture.ReadShapeMarkup(shape);

            A.GradientFill localFill = openXmlShape.ShapeProperties
                .GetFirstChild<A.GradientFill>()!;
            A.GradientFill localOutlineFill = openXmlShape.ShapeProperties
                .GetFirstChild<A.Outline>()!
                .GetFirstChild<A.GradientFill>()!;
            Assert.All(localFill.Descendants<A.GradientStop>(), stop =>
                Assert.Equal(60000, stop.Descendants<A.Alpha>()
                    .Single().Val!.Value));
            Assert.All(localOutlineFill.Descendants<A.GradientStop>(), stop =>
                Assert.Equal(60000, stop.Descendants<A.Alpha>()
                    .Single().Val!.Value));
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void PowerPointSlide_RejectsNonFiniteCustomGeometryOpacityBeforeMutation() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            OfficeShape invalidFill = OfficeShape.Polygon(
                new OfficePoint(0, 0), new OfficePoint(100, 0),
                new OfficePoint(50, 100));
            invalidFill.FillColor = OfficeColor.FromRgb(14, 165, 233);
            invalidFill.FillOpacity = double.NaN;
            OfficeShape invalidStroke = OfficeShape.Path(
                OfficePathCommand.MoveTo(0, 0),
                OfficePathCommand.LineTo(100, 100));
            invalidStroke.StrokeColor = OfficeColor.FromRgb(37, 99, 235);
            invalidStroke.StrokeOpacity = double.PositiveInfinity;

            Assert.Throws<ArgumentException>(() => slide
                .AddCustomGeometry(invalidFill, OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(80)));
            Assert.Throws<ArgumentException>(() => slide
                .AddCustomGeometry(invalidStroke, OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(80)));
            Assert.Empty(slide.Shapes);
        }

        [Fact]
        public void PowerPointSlide_AuthorsSharedPolygonAndRejectsNonFreeformDescriptors() {
            OfficeShape polygon = OfficeShape.Polygon(
                new OfficePoint(0, 0),
                new OfficePoint(100, 0),
                new OfficePoint(75, 100),
                new OfficePoint(25, 100));
            polygon.FillColor = OfficeColor.FromRgb(34, 197, 94);

            using var stream = new System.IO.MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddCustomGeometry(
                polygon, OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(1), OfficeIMO.OfficeLength.Centimeters(4), OfficeIMO.OfficeLength.Centimeters(3), "Shared polygon");
            Assert.Null(shape.ShapeType);
            Assert.Throws<ArgumentException>(() => slide.AddCustomGeometry(
                OfficeShape.Rectangle(10, 10), OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(0), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10)));
        }

        [Fact]
        public void PowerPointSlide_RejectsUnrepresentableCustomGeometryCoordinatesBeforeMutation() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            int originalShapeCount = slide.Shapes.Count;
            OfficeShape infiniteNormalized = OfficeShape.Path(double.Epsilon,
                100D, OfficePathCommand.MoveTo(0D, 0D),
                OfficePathCommand.LineTo(1D, 1D));
            OfficeShape outOfRangeNormalized = OfficeShape.Path(1D, 100D,
                OfficePathCommand.MoveTo(0D, 0D),
                OfficePathCommand.LineTo(300000000D, 1D));

            Assert.Throws<ArgumentException>(() =>
                slide.AddCustomGeometry(infiniteNormalized,
                    OfficeIMO.OfficeLength.Points(0D), OfficeIMO.OfficeLength.Points(0D), OfficeIMO.OfficeLength.Points(100D), OfficeIMO.OfficeLength.Points(100D)));
            Assert.Throws<ArgumentException>(() =>
                slide.AddCustomGeometry(outOfRangeNormalized,
                    OfficeIMO.OfficeLength.Points(0D), OfficeIMO.OfficeLength.Points(0D), OfficeIMO.OfficeLength.Points(100D), OfficeIMO.OfficeLength.Points(100D)));
            Assert.Equal(originalShapeCount, slide.Shapes.Count);
            Assert.Empty(presentation.ValidateWithSchema());
        }

    }
}
