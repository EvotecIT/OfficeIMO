using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public class PowerPointShapeEffectsTests {
        [Fact]
        public void ReadsLocalEffectParametersAfterSavingAndClearing() {
            using var deck = PowerPointDocument.Create();
            var rectangle = deck.AddSlide().AddRectangle(OfficeLength.Zero, OfficeLength.Zero, OfficeLength.Points(80), OfficeLength.Points(40));
            rectangle.Shadow(OfficeColor.Accent1, angleDegrees: 135, opacity: 0.6, rotateWithShape: true);
            rectangle.Glow(OfficeColor.Parse("FF0000"), OfficeLength.Points(6), opacity: 0.35);
            rectangle.SoftEdges(OfficeLength.Points(2));
            rectangle.Blur(OfficeLength.Points(3), grow: true);
            rectangle.Reflection(startOpacityPercent: 70, endPositionPercent: 95);
            using var loaded = PowerPointDocument.Load(new MemoryStream(deck.ToBytes()));
            var shape = Assert.Single(loaded.Slides[0].Shapes);
            var shadow = Assert.IsType<PowerPointShadowEffect>(shape.ShadowEffect);
            Assert.Equal(OfficeColor.Accent1, shadow.Color);
            Assert.Equal((135D, 0.6D, true), (shadow.AngleDegrees, shadow.Opacity, shadow.RotateWithShape));
            Assert.Equal(OfficeColor.Parse("FF0000"), shape.GlowEffect!.Color);
            Assert.Equal(0.35D, shape.GlowEffect.Opacity);
            Assert.Equal(OfficeLength.Points(2), shape.SoftEdgeRadius);
            Assert.Equal((OfficeLength.Points(3), true), (shape.BlurEffect!.Radius, shape.BlurEffect.Grow));
            var reflection = Assert.IsType<PowerPointReflectionEffect>(shape.ReflectionEffect);
            Assert.Equal((70D, 95D, PowerPointRectangleAlignment.Bottom),
                (reflection.StartOpacityPercent, reflection.EndPositionPercent, reflection.Alignment));
            shape.ClearShadow();
            shape.ClearGlow();
            shape.ClearBlur();
            shape.ClearReflection();
            shape.ClearSoftEdges();
            Assert.Null(shape.ShadowEffect);
            Assert.Null(shape.GlowEffect);
            Assert.Null(shape.BlurEffect);
            Assert.Null(shape.ReflectionEffect);
            Assert.Null(shape.SoftEdgeRadius);
        }

        [Fact]
        public void CanSetAndClearShapeShadow() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape shadow = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "ShadowRect");
                    shadow.Shadow(OfficeColor.Parse("000000"), blur: OfficeIMO.OfficeLength.Points(6), distance: OfficeIMO.OfficeLength.Points(5), angleDegrees: 270, opacity: 0.6);

                    PowerPointAutoShape clear = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(3000), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "ClearRect");
                    clear.Shadow(OfficeColor.Parse("FF0000"), blur: OfficeIMO.OfficeLength.Points(4), distance: OfficeIMO.OfficeLength.Points(3), angleDegrees: 45, opacity: 0.8);
                    clear.ClearShadow();

                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape shadowShape = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "ShadowRect");
                    Shape clearShape = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "ClearRect");

                    A.OuterShadow? shadow = shadowShape.ShapeProperties?
                        .GetFirstChild<A.EffectList>()?
                        .GetFirstChild<A.OuterShadow>();
                    Assert.NotNull(shadow);

                    A.RgbColorModelHex? color = shadow?.GetFirstChild<A.RgbColorModelHex>();
                    Assert.Equal("000000", color?.Val?.Value);
                    Assert.Equal(60000, color?.GetFirstChild<A.Alpha>()?.Val?.Value);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(6).ToEmus(), shadow?.BlurRadius?.Value);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(5).ToEmus(), shadow?.Distance?.Value);
                    Assert.Equal(16200000, shadow?.Direction?.Value);

                    A.OuterShadow? clearedShadow = clearShape.ShapeProperties?
                        .GetFirstChild<A.EffectList>()?
                        .GetFirstChild<A.OuterShadow>();
                    Assert.Null(clearedShadow);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetGlowAndSoftEdges() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape glowShape = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "GlowRect");
                    glowShape.Glow(OfficeColor.Parse("FF00FF"), radius: OfficeIMO.OfficeLength.Points(5), opacity: 0.75);
                    glowShape.SoftEdges(OfficeIMO.OfficeLength.Points(3));

                    PowerPointAutoShape clearShape = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(3000), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "ClearEffectsRect");
                    clearShape.Glow(OfficeColor.Parse("00FF00"), radius: OfficeIMO.OfficeLength.Points(4), opacity: 0.9);
                    clearShape.SoftEdges(OfficeIMO.OfficeLength.Points(2));
                    clearShape.ClearGlow();
                    clearShape.ClearSoftEdges();

                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape glowXml = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "GlowRect");
                    Shape clearXml = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "ClearEffectsRect");

                    A.EffectList? effects = glowXml.ShapeProperties?.GetFirstChild<A.EffectList>();
                    Assert.NotNull(effects);

                    A.Glow? glow = effects?.GetFirstChild<A.Glow>();
                    Assert.NotNull(glow);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(5).ToEmus(), glow?.Radius?.Value);

                    A.RgbColorModelHex? color = glow?.GetFirstChild<A.RgbColorModelHex>();
                    Assert.Equal("FF00FF", color?.Val?.Value);
                    Assert.Equal(75000, color?.GetFirstChild<A.Alpha>()?.Val?.Value);

                    A.SoftEdge? softEdge = effects?.GetFirstChild<A.SoftEdge>();
                    Assert.NotNull(softEdge);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(3).ToEmus(), softEdge?.Radius?.Value);

                    A.EffectList? clearedEffects = clearXml.ShapeProperties?.GetFirstChild<A.EffectList>();
                    Assert.Null(clearedEffects?.GetFirstChild<A.Glow>());
                    Assert.Null(clearedEffects?.GetFirstChild<A.SoftEdge>());
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void CanSetBlurAndReflection() {
            string filePath = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape blurShape = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "BlurRect");
                    blurShape.Blur(OfficeIMO.OfficeLength.Points(5), grow: true);

                    PowerPointAutoShape reflectionShape = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(3000), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "ReflectionRect");
                    reflectionShape.Reflection(blur: OfficeIMO.OfficeLength.Points(6), distance: OfficeIMO.OfficeLength.Points(4),
                        directionDegrees: 270, fadeDirectionDegrees: 90,
                        startOpacityPercent: 60, endOpacityPercent: 0,
                        startPositionPercent: 0, endPositionPercent: 100,
                        alignment: PowerPointRectangleAlignment.Bottom,
                        rotateWithShape: true);

                    presentation.Save();
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape blurXml = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "BlurRect");
                    Shape reflectionXml = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(shape => shape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "ReflectionRect");

                    A.Blur? blur = blurXml.ShapeProperties?.GetFirstChild<A.EffectList>()?.GetFirstChild<A.Blur>();
                    Assert.NotNull(blur);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(5).ToEmus(), blur?.Radius?.Value);
                    Assert.True(blur?.Grow?.Value == true);

                    A.Reflection? reflection = reflectionXml.ShapeProperties?.GetFirstChild<A.EffectList>()?
                        .GetFirstChild<A.Reflection>();
                    Assert.NotNull(reflection);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(6).ToEmus(), reflection?.BlurRadius?.Value);
                    Assert.Equal(global::OfficeIMO.OfficeLength.Points(4).ToEmus(), reflection?.Distance?.Value);
                    Assert.Equal(16200000, reflection?.Direction?.Value);
                    Assert.Equal(5400000, reflection?.FadeDirection?.Value);
                    Assert.Equal(60000, reflection?.StartOpacity?.Value);
                    Assert.Equal(0, reflection?.EndAlpha?.Value);
                    Assert.Equal(0, reflection?.StartPosition?.Value);
                    Assert.Equal(100000, reflection?.EndPosition?.Value);
                    Assert.Equal(A.RectangleAlignmentValues.Bottom, reflection?.Alignment?.Value);
                    Assert.True(reflection?.RotateWithShape?.Value == true);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
                }
            }
        }

        [Fact]
        public void ShapePropertiesStayInSchemaOrderWhenStylingAfterEffects() {
            string filePath = CreateTempFilePath(".pptx");
            try {
                using (PowerPointDocument presentation = PowerPointDocument.Create(filePath)) {
                    PowerPointSlide slide = presentation.AddSlide();
                    PowerPointAutoShape shape = slide.AddRectangle(OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(0), OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(2000), "StyledAfterEffects");

                    shape.SoftEdges(OfficeIMO.OfficeLength.Points(2));
                    shape.Reflection(blur: OfficeIMO.OfficeLength.Points(2), distance: OfficeIMO.OfficeLength.Points(1), startOpacityPercent: 20);
                    shape.Shadow(OfficeColor.Parse("000000"), blur: OfficeIMO.OfficeLength.Points(6), distance: OfficeIMO.OfficeLength.Points(3), opacity: 0.45);
                    shape.Glow(OfficeColor.Parse("F26A3D"), radius: OfficeIMO.OfficeLength.Points(3), opacity: 0.7);
                    shape.FillColor = OfficeColor.Parse("EFE8DA");
                    shape.FillOpacity = 0.92D;
                    shape.StrokeColor = OfficeColor.Parse("6B6EA8");
                    shape.StrokeWidth = global::OfficeIMO.OfficeLength.Points(1.2);

                    presentation.Save();
                    Assert.Empty(presentation.ValidateWithSchema());
                }

                using (PresentationDocument document = PresentationDocument.Open(filePath, false)) {
                    SlidePart slidePart = document.PresentationPart!.SlideParts.First();
                    Shape shape = slidePart.Slide.CommonSlideData!.ShapeTree!.Elements<Shape>()
                        .First(xmlShape => xmlShape.NonVisualShapeProperties?.NonVisualDrawingProperties?.Name?.Value == "StyledAfterEffects");

                    var shapePropertyChildren = shape.ShapeProperties!.ChildElements.ToList();
                    int fillIndex = shapePropertyChildren.FindIndex(child => child is A.SolidFill);
                    int outlineIndex = shapePropertyChildren.FindIndex(child => child is A.Outline);
                    int effectsIndex = shapePropertyChildren.FindIndex(child => child is A.EffectList);

                    Assert.True(fillIndex >= 0);
                    Assert.True(outlineIndex >= 0);
                    Assert.True(effectsIndex >= 0);
                    Assert.True(fillIndex < outlineIndex);
                    Assert.True(outlineIndex < effectsIndex);

                    var effectChildren = shape.ShapeProperties.GetFirstChild<A.EffectList>()!.ChildElements.ToList();
                    int glowIndex = effectChildren.FindIndex(child => child is A.Glow);
                    int shadowIndex = effectChildren.FindIndex(child => child is A.OuterShadow);
                    int reflectionIndex = effectChildren.FindIndex(child => child is A.Reflection);
                    int softEdgeIndex = effectChildren.FindIndex(child => child is A.SoftEdge);

                    Assert.True(glowIndex >= 0);
                    Assert.True(shadowIndex >= 0);
                    Assert.True(reflectionIndex >= 0);
                    Assert.True(softEdgeIndex >= 0);
                    Assert.True(glowIndex < shadowIndex);
                    Assert.True(shadowIndex < reflectionIndex);
                    Assert.True(reflectionIndex < softEdgeIndex);
                }
            } finally {
                if (File.Exists(filePath)) {
                    File.Delete(filePath);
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
