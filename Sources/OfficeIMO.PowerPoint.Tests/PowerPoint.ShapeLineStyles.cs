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
                    line.OutlineColor = OfficeColor.Parse("FF0000");
                    line.OutlineDash = PowerPointLineDashStyle.Dash;
                    line.SetLineEnds(OfficeLineMarkerKind.Triangle, OfficeLineMarkerKind.Stealth, PowerPointLineEndWidth.Medium, PowerPointLineEndLength.Medium);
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
                    line.OutlineColor = OfficeColor.Parse("156082");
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
                    line.SetLineEnds(null, OfficeLineMarkerKind.Triangle, PowerPointLineEndWidth.Medium, PowerPointLineEndLength.Medium);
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
                    int headIndex = children.FindIndex(child => child is A.HeadEnd);

                    Assert.True(roundIndex >= 0);
                    Assert.True(headIndex >= 0);
                    Assert.True(roundIndex < headIndex);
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

                    line.SetLineEnds(OfficeLineMarkerKind.Triangle, OfficeLineMarkerKind.Stealth, PowerPointLineEndWidth.Medium, PowerPointLineEndLength.Medium);
                    line.OutlineColor = OfficeColor.Parse("156082");
                    line.OutlineDash = PowerPointLineDashStyle.DashDot;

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
            noFillShape.OutlineColor = OfficeColor.Parse("112233");
            Shape noFillMarkup = PowerPointPackageFixture.ReadShapeMarkup(noFillShape);
            A.Outline noFillOutline = noFillMarkup.ShapeProperties!.GetFirstChild<A.Outline>()!;
            noFillOutline.RemoveAllChildren<A.SolidFill>();
            noFillOutline.PrependChild(new A.NoFill());

            PowerPointPackageFixture.WriteShapeMarkup(noFillShape, noFillMarkup);
            noFillShape.OutlineTransparency = 40;
            noFillOutline = PowerPointPackageFixture.ReadShapeMarkup(noFillShape).ShapeProperties!.GetFirstChild<A.Outline>()!;

            Assert.NotNull(noFillOutline.GetFirstChild<A.NoFill>());
            Assert.Null(noFillOutline.GetFirstChild<A.SolidFill>());
            Assert.Null(noFillShape.OutlineTransparency);

            PowerPointAutoShape gradientShape = slide.AddRectangle(
                OfficeIMO.OfficeLength.Points(130), OfficeIMO.OfficeLength.Points(10), OfficeIMO.OfficeLength.Points(100), OfficeIMO.OfficeLength.Points(60));
            gradientShape.OutlineColor = OfficeColor.Parse("445566");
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
            gradientShape.OutlineTransparency = 60;
            gradientOutline = PowerPointPackageFixture.ReadShapeMarkup(gradientShape).ShapeProperties!.GetFirstChild<A.Outline>()!;

            Assert.Null(gradientOutline.GetFirstChild<A.SolidFill>());
            gradient = gradientOutline.GetFirstChild<A.GradientFill>()!;
            Assert.All(gradient.Descendants<A.GradientStop>(), stop =>
                Assert.Equal(40000, stop.Descendants<A.Alpha>()
                    .Single().Val!.Value));
            Assert.Equal(60, gradientShape.OutlineTransparency);
            gradientShape.OutlineTransparency = null;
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
            Assert.Equal(35, shape.OutlineTransparency);
            shape.OutlineTransparency = null;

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
            noFillShape.FillTransparency = 40;
            noFillProperties = PowerPointPackageFixture.ReadShapeMarkup(noFillShape).ShapeProperties!;

            Assert.NotNull(noFillProperties.GetFirstChild<A.NoFill>());
            Assert.Null(noFillProperties.GetFirstChild<A.SolidFill>());
            Assert.Null(noFillShape.FillTransparency);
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
            gradientShape.FillTransparency = 60;
            gradientProperties = PowerPointPackageFixture.ReadShapeMarkup(gradientShape).ShapeProperties!;

            Assert.Null(gradientProperties.GetFirstChild<A.SolidFill>());
            gradient = gradientProperties.GetFirstChild<A.GradientFill>()!;
            Assert.All(gradient.Descendants<A.GradientStop>(), stop =>
                Assert.Equal(40000, stop.Descendants<A.Alpha>()
                    .Single().Val!.Value));
            Assert.Equal(60, gradientShape.FillTransparency);
            gradientShape.FillTransparency = null;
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
            shape.FillTransparency = 35;
            properties = PowerPointPackageFixture.ReadShapeMarkup(shape).ShapeProperties!;

            A.Blip blip = properties.GetFirstChild<A.BlipFill>()!.Blip!;
            Assert.Equal(65000, blip.GetFirstChild<A.AlphaModulationFixed>()!
                .Amount!.Value);
            Assert.DoesNotContain(blip.ChildElements,
                child => child.LocalName != "alphaModFix"
                    && child.LocalName.StartsWith("alpha",
                        StringComparison.Ordinal));
            Assert.Equal(35, shape.FillTransparency);
            shape.FillTransparency = null;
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
            shape.OutlineColor = OfficeColor.Parse("445566");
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
            shape.FillTransparency = 20;
            shape.OutlineTransparency = 30;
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
            Assert.Equal(20, shape.FillTransparency);
            Assert.Equal(30, shape.OutlineTransparency);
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
                shape.FillTransparency = 35);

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
