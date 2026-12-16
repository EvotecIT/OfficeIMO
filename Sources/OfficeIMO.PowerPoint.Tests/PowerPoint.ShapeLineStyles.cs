using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.PowerPoint;
using OfficeIMO.Tests.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointShapeLineStylesTests {
        [Fact]
        public void CanSetLineDashAndArrowheads() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape line = slide.AddLine(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(0), "ArrowLine");
                    line.StrokeColor = OfficeColor.Parse("FF0000");
                    line.StrokeDashStyle = OfficeStrokeDashStyle.Dash;
                    line.StartArrow = OfficeLineMarkerKind.Triangle;
                    line.EndArrow = OfficeLineMarkerKind.Stealth;
                    line.StartArrowWidth = OfficeLineMarkerSize.Medium;
                    line.EndArrowWidth = OfficeLineMarkerSize.Medium;
                    line.StartArrowLength = OfficeLineMarkerSize.Medium;
                    line.EndArrowLength = OfficeLineMarkerSize.Medium;
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape lineShape = slidePart.Slide.CommonSlideData!.ShapeTree!
                        .Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "ArrowLine");

                    A.Outline outline = lineShape.ShapeProperties!.GetFirstChild<A.Outline>()!;
                    Assert.Equal(A.PresetLineDashValues.Dash, outline.GetFirstChild<A.PresetDash>()?.Val?.Value);

                    A.HeadEnd? head = outline.GetFirstChild<A.HeadEnd>();
                    A.TailEnd? tail = outline.GetFirstChild<A.TailEnd>();
                    Assert.Equal(A.LineEndValues.Triangle, head?.Type?.Value);
                    Assert.Equal(A.LineEndValues.Stealth, tail?.Type?.Value);
                    Assert.Equal(A.LineEndWidthValues.Medium, head?.Width?.Value);
                    Assert.Equal(A.LineEndLengthValues.Medium, head?.Length?.Value);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void LineEndsStayAfterExistingLineJoinNodes() {
            string filePath = CreateTempFilePath(".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape line = slide.AddLine(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(0), "JoinedArrowLine");
                    line.StrokeColor = OfficeColor.Parse("156082");
                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, true)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape lineShape = slidePart.Slide.CommonSlideData!.ShapeTree!
                        .Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "JoinedArrowLine");
                    A.Outline outline = lineShape.ShapeProperties!.GetFirstChild<A.Outline>()!;
                    outline.Append(new A.Round());
                    slidePart.Slide.Save();
                }

                using (PowerPointDocument presentation = PowerPointDocument.Load(filePath)) {
                    PowerPointShape line = presentation.Slides[0].GetShape("JoinedArrowLine")!;
                    line.EndArrow = OfficeLineMarkerKind.Triangle;
                    line.EndArrowWidth = OfficeLineMarkerSize.Medium;
                    line.EndArrowLength = OfficeLineMarkerSize.Medium;
                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    OpenXmlValidator validator = new(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(document));

                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape lineShape = slidePart.Slide.CommonSlideData!.ShapeTree!
                        .Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "JoinedArrowLine");
                    A.Outline outline = lineShape.ShapeProperties!.GetFirstChild<A.Outline>()!;
                    var children = outline.ChildElements.ToList();
                    int roundIndex = children.FindIndex(child => child is A.Round);
                    int tailIndex = children.FindIndex(child => child is A.TailEnd);

                    Assert.True(roundIndex >= 0);
                    Assert.True(tailIndex >= 0);
                    Assert.True(roundIndex < tailIndex);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void OutlineChildrenStayInSchemaOrderWhenStylingAfterArrowheads() {
            string filePath = CreateTempFilePath(".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape line = slide.AddLine(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(0), "ReverseStyledArrowLine");

                    line.StartArrow = OfficeLineMarkerKind.Triangle;
                    line.EndArrow = OfficeLineMarkerKind.Stealth;
                    line.StartArrowWidth = OfficeLineMarkerSize.Medium;
                    line.EndArrowWidth = OfficeLineMarkerSize.Medium;
                    line.StartArrowLength = OfficeLineMarkerSize.Medium;
                    line.EndArrowLength = OfficeLineMarkerSize.Medium;
                    line.StrokeColor = OfficeColor.Parse("156082");
                    line.StrokeDashStyle = OfficeStrokeDashStyle.DashDot;

                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    OpenXmlValidator validator = new(FileFormatVersions.Microsoft365);
                    Assert.Empty(validator.Validate(document));

                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape lineShape = slidePart.Slide.CommonSlideData!.ShapeTree!
                        .Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "ReverseStyledArrowLine");

                    A.Outline outline = lineShape.ShapeProperties!.GetFirstChild<A.Outline>()!;
                    var children = outline.ChildElements.ToList();
                    int fillIndex = children.FindIndex(child => child is A.SolidFill);
                    int dashIndex = children.FindIndex(child => child is A.PresetDash);
                    int headIndex = children.FindIndex(child => child is A.HeadEnd);
                    int tailIndex = children.FindIndex(child => child is A.TailEnd);

                    Assert.True(fillIndex >= 0);
                    Assert.True(dashIndex >= 0);
                    Assert.True(headIndex >= 0);
                    Assert.True(tailIndex >= 0);
                    Assert.True(fillIndex < dashIndex);
                    Assert.True(dashIndex < headIndex);
                    Assert.True(headIndex < tailIndex);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void OutlineTransparencyPreservesActiveNonSolidFillChoice() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape noFillShape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            noFillShape.StrokeColor = OfficeColor.Parse("112233");
            Shape noFillMarkup = PowerPointPackageFixture.ReadShapeMarkup(noFillShape);
            A.Outline noFillOutline = noFillMarkup.ShapeProperties!.GetFirstChild<A.Outline>()!;
            noFillOutline.RemoveAllChildren<A.SolidFill>();
            noFillOutline.PrependChild(new A.NoFill());

            PowerPointPackageFixture.WriteShapeMarkup(noFillShape, noFillMarkup);
            noFillShape.StrokeOpacity = 0.6D;
            noFillOutline = PowerPointPackageFixture.ReadShapeMarkup(noFillShape).ShapeProperties!.GetFirstChild<A.Outline>()!;

            Assert.NotNull(noFillOutline.GetFirstChild<A.NoFill>());
            Assert.Null(noFillOutline.GetFirstChild<A.SolidFill>());
            Assert.Null(noFillShape.StrokeOpacity);

            PowerPointAutoShape gradientShape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(130), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            gradientShape.StrokeColor = OfficeColor.Parse("445566");
            Shape gradientMarkup = PowerPointPackageFixture.ReadShapeMarkup(gradientShape);
            A.Outline gradientOutline = gradientMarkup.ShapeProperties!.GetFirstChild<A.Outline>()!;
            gradientOutline.RemoveAllChildren<A.SolidFill>();
            var gradient = new A.GradientFill(
                new A.GradientStopList(
                    new A.GradientStop(
                        new A.RgbColorModelHex { Val = "112233" }) {
                        Position = 0
                    },
                    new A.GradientStop(
                        new A.RgbColorModelHex { Val = "AABBCC" }) {
                        Position = 100000
                    }),
                new A.LinearGradientFill { Angle = 0, Scaled = true });
            gradientOutline.PrependChild(gradient);

            PowerPointPackageFixture.WriteShapeMarkup(gradientShape, gradientMarkup);
            gradientShape.StrokeOpacity = 0.4D;
            gradientOutline = PowerPointPackageFixture.ReadShapeMarkup(gradientShape).ShapeProperties!.GetFirstChild<A.Outline>()!;

            Assert.Null(gradientOutline.GetFirstChild<A.SolidFill>());
            gradient = gradientOutline.GetFirstChild<A.GradientFill>()!;
            Assert.All(gradient.Descendants<A.GradientStop>(), stop =>
                Assert.Equal(40000, stop.Descendants<A.Alpha>()
                    .Single().Val!.Value));
            Assert.Equal(0.4D, gradientShape.StrokeOpacity!.Value, 3);
            gradientShape.StrokeOpacity = null;
            gradient = PowerPointPackageFixture.ReadShapeMarkup(gradientShape).ShapeProperties!.GetFirstChild<A.Outline>()!.GetFirstChild<A.GradientFill>()!;
            Assert.DoesNotContain(gradient.Descendants<A.Alpha>(), _ => true);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void ClearingOutlineTransparencyRemovesStyleReferenceAlpha() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointAutoShape shape = presentation.AddSlide()
                .AddRectangle(OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            Shape nativeShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            nativeShape.ShapeProperties!.GetFirstChild<A.Outline>()?.Remove();
            nativeShape.ShapeStyle = new ShapeStyle(
                new A.LineReference(new A.SchemeColor {
                    Val = A.SchemeColorValues.Accent1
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
            A.LineReference reference = nativeShape.ShapeStyle.LineReference!;
            OpenXmlCompositeElement color = Assert.IsAssignableFrom<
                OpenXmlCompositeElement>(reference.ChildElements.Single());
            color.Append(new A.Alpha { Val = 65000 });

            PowerPointPackageFixture.WriteShapeMarkup(shape, nativeShape);
            Assert.Equal(0.65D, shape.StrokeOpacity!.Value, 3);
            shape.StrokeOpacity = null;

            nativeShape = PowerPointPackageFixture.ReadShapeMarkup(shape);
            Assert.Null(nativeShape.ShapeStyle!.LineReference!.Descendants<A.Alpha>().SingleOrDefault());
            Assert.Null(nativeShape.ShapeProperties
                .GetFirstChild<A.Outline>());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void FillTransparencyPreservesActiveNonSolidFillChoice() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape noFillShape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            Shape noFillMarkup = PowerPointPackageFixture.ReadShapeMarkup(noFillShape);
            ShapeProperties noFillProperties = noFillMarkup.ShapeProperties!;
            noFillProperties.InsertAfter(new A.NoFill(),
                noFillProperties.GetFirstChild<A.PresetGeometry>()!);

            PowerPointPackageFixture.WriteShapeMarkup(noFillShape, noFillMarkup);
            noFillShape.FillOpacity = 0.6D;
            noFillProperties = PowerPointPackageFixture.ReadShapeMarkup(noFillShape).ShapeProperties!;

            Assert.NotNull(noFillProperties.GetFirstChild<A.NoFill>());
            Assert.Null(noFillProperties.GetFirstChild<A.SolidFill>());
            Assert.Null(noFillShape.FillOpacity);
            noFillShape.FillColor = OfficeColor.Parse("445566");
            noFillProperties = PowerPointPackageFixture.ReadShapeMarkup(noFillShape).ShapeProperties!;
            Assert.Null(noFillProperties.GetFirstChild<A.NoFill>());
            Assert.Equal("445566", noFillProperties
                .GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val!.Value);

            PowerPointAutoShape gradientShape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(130), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            Shape gradientMarkup = PowerPointPackageFixture.ReadShapeMarkup(gradientShape);
            ShapeProperties gradientProperties = gradientMarkup.ShapeProperties!;
            var gradient = new A.GradientFill(
                new A.GradientStopList(
                    new A.GradientStop(
                        new A.RgbColorModelHex { Val = "112233" }) {
                        Position = 0
                    },
                    new A.GradientStop(
                        new A.RgbColorModelHex { Val = "AABBCC" }) {
                        Position = 100000
                    }),
                new A.LinearGradientFill { Angle = 0, Scaled = true });
            gradientProperties.InsertAfter(gradient,
                gradientProperties.GetFirstChild<A.PresetGeometry>()!);

            PowerPointPackageFixture.WriteShapeMarkup(gradientShape, gradientMarkup);
            gradientShape.FillOpacity = 0.4D;
            gradientProperties = PowerPointPackageFixture.ReadShapeMarkup(gradientShape).ShapeProperties!;

            Assert.Null(gradientProperties.GetFirstChild<A.SolidFill>());
            gradient = gradientProperties.GetFirstChild<A.GradientFill>()!;
            Assert.All(gradient.Descendants<A.GradientStop>(), stop =>
                Assert.Equal(40000, stop.Descendants<A.Alpha>()
                    .Single().Val!.Value));
            Assert.Equal(0.4D, gradientShape.FillOpacity!.Value, 3);
            gradientShape.FillOpacity = null;
            gradient = PowerPointPackageFixture.ReadShapeMarkup(gradientShape).ShapeProperties!.GetFirstChild<A.GradientFill>()!;
            Assert.DoesNotContain(gradient.Descendants<A.Alpha>(), _ => true);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void FillTransparencyMutatesPictureFillAlpha() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            PowerPointAutoShape shape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            const string partName = "/ppt/media/fixture-shape-fill.png";
            presentation.EditablePackage!.CreateBinaryPart(partName, "image/png", PdfPngTestImages.CreateRgbPng(37, 99, 235));
            string relationshipId = presentation.EditablePackage.AddRelationship(slide.PartRef.Name,
                OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "image", partName);
            Shape native = PowerPointPackageFixture.ReadShapeMarkup(shape);
            ShapeProperties properties = native.ShapeProperties!;
            properties.RemoveAllChildren<A.SolidFill>();
            properties.InsertAfter(new A.BlipFill(
                    new A.Blip(
                        new A.AlphaModulation { Val = 50000 },
                        new A.AlphaOffset { Val = 10000 },
                        new A.AlphaReplace { Alpha = 90000 }) {
                        Embed = relationshipId
                    },
                    new A.Stretch(new A.FillRectangle())),
                properties.GetFirstChild<A.PresetGeometry>()!);

            PowerPointPackageFixture.WriteShapeMarkup(shape, native);
            shape.FillOpacity = 0.65D;
            properties = PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties!;

            A.Blip blip = properties.GetFirstChild<A.BlipFill>()!.Blip!;
            Assert.Equal(65000, blip.GetFirstChild<A.AlphaModulationFixed>()!
                .Amount!.Value);
            Assert.DoesNotContain(blip.ChildElements,
                child => child.LocalName != "alphaModFix"
                    && child.LocalName.StartsWith("alpha",
                        StringComparison.Ordinal));
            Assert.Equal(0.65D, shape.FillOpacity!.Value, 3);
            shape.FillOpacity = null;
            Assert.Null(PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties!.GetFirstChild<A.BlipFill>()!
                .Blip!.GetFirstChild<A.AlphaModulationFixed>());
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void TransparencySettersReplaceCompetingColorAlphaTransforms() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointAutoShape shape = presentation.AddSlide()
                .AddRectangle(OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            shape.FillColor = OfficeColor.Parse("112233");
            shape.StrokeColor = OfficeColor.Parse("445566");
            Shape native = PowerPointPackageFixture.ReadShapeMarkup(shape);
            ShapeProperties properties = native.ShapeProperties!;
            A.RgbColorModelHex fillColor = properties
                .GetFirstChild<A.SolidFill>()!.RgbColorModelHex!;
            A.RgbColorModelHex outlineColor = properties
                .GetFirstChild<A.Outline>()!
                .GetFirstChild<A.SolidFill>()!.RgbColorModelHex!;
            fillColor.Append(new A.Alpha { Val = 90000 },
                new A.AlphaModulation { Val = 50000 });
            outlineColor.Append(new A.Alpha { Val = 90000 },
                new A.AlphaModulation { Val = 50000 });

            PowerPointPackageFixture.WriteShapeMarkup(shape, native);
            shape.FillOpacity = 0.8D;
            shape.StrokeOpacity = 0.7D;
            properties = PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties!;
            fillColor = properties.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!;
            outlineColor = properties.GetFirstChild<A.Outline>()!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!;

            Assert.Equal(80000, Assert.Single(
                fillColor.Elements<A.Alpha>()).Val!.Value);
            Assert.Equal(70000, Assert.Single(
                outlineColor.Elements<A.Alpha>()).Val!.Value);
            Assert.DoesNotContain(fillColor.ChildElements,
                child => child.LocalName != "alpha"
                    && child.LocalName.StartsWith("alpha",
                        StringComparison.Ordinal));
            Assert.DoesNotContain(outlineColor.ChildElements,
                child => child.LocalName != "alpha"
                    && child.LocalName.StartsWith("alpha",
                        StringComparison.Ordinal));
            Assert.Equal(0.8D, shape.FillOpacity!.Value, 3);
            Assert.Equal(0.7D, shape.StrokeOpacity!.Value, 3);
            Assert.Empty(presentation.ValidateWithSchema());
        }

        [Fact]
        public void FillTransparencyRejectsInheritedGroupFill() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointAutoShape shape = presentation.AddSlide()
                .AddRectangle(OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            Shape native = PowerPointPackageFixture.ReadShapeMarkup(shape);
            ShapeProperties properties = native.ShapeProperties!;
            properties.RemoveAllChildren<A.SolidFill>();
            properties.InsertAfter(new A.GroupFill(),
                properties.GetFirstChild<A.PresetGeometry>()!);

            PowerPointPackageFixture.WriteShapeMarkup(shape, native);
            Assert.Throws<NotSupportedException>(() =>
                shape.FillOpacity = 0.65D);

            properties = PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties!;
            Assert.NotNull(properties.GetFirstChild<A.GroupFill>());
            Assert.Null(properties.GetFirstChild<A.SolidFill>());
        }

        private static string CreateTempFilePath(string extension) {
            string path = Path.GetTempFileName();
            File.Delete(path);
            return Path.ChangeExtension(path, extension);
        }
    }
}
