using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        private const double DrawingMlAngleUnitsPerDegree = 60000D;

        /// <summary>
        /// Gives a shape with an opaque fill its shadow and glow as properties of the shape. Returns false when they need what the
        /// shape paints, as for transparent fills, or when there is an effect that is not a property.
        /// </summary>
        private static bool TryApplyShapeEffects(OfficeShape target, OfficeXmlNode effects, OfficeXmlNode placeholder, PowerPointShape source, PowerPointShapePaintContext context) {
            if (effects.IsNone || effects.FirstChild.IsNone) return true;
            bool opaque = target.FillColor is { A: 255 } && target.Kind != OfficeShapeKind.Line
                && (target.FillGradient?.Stops.All(stop => stop.Color.A == 255) ?? true) && (target.FillRadialGradient?.Stops.All(stop => stop.Color.A == 255) ?? true);
            if (!opaque || !effects.Child(D, "softEdge").IsNone || !effects.Child(D, "innerShdw").IsNone) return false;

            ShapeShadow? shadow = ResolveShadow(effects.Child(D, "outerShdw"), placeholder, source, context);
            if (shadow is { IsPlain: false }) return false;
            if (shadow is { } plain) {
                (double offsetX, double offsetY) = plain.Offset(source.Rotation ?? 0D);
                // The shared shadow blurs with half of its radius as the standard deviation, PowerPoint with a third.
                target.Shadow = new OfficeShadow(OfficeColor.FromRgb(plain.Color.R, plain.Color.G, plain.Color.B), plain.Color.A / 255D, offsetX, offsetY, plain.Blur * 2D / 3D);
            }
            if (ResolveGlow(effects.Child(D, "glow"), placeholder, source, context) is { } glow)
                target.Glow = new OfficeGlow(OfficeColor.FromRgb(glow.Color.R, glow.Color.G, glow.Color.B), glow.Color.A / 255D, glow.Radius);
            ReportMissingEffects(effects, source, context);
            return true;
        }

        /// <summary>
        /// Adds a turned drawing with the effects of its shape or group. They follow what the drawing paints together, including the
        /// text of a shape without an opaque fill, which the caller adds afterwards.
        /// </summary>
        private static void AddDrawingEffects(OfficeDrawing target, OfficeDrawing body, OfficeDrawing? text, OfficeXmlNode effects, OfficeXmlNode placeholder,
            PowerPointShape source, double width, double height, double rotation, PowerPointShapePaintContext context, PowerPointDrawnPart drawn = PowerPointDrawnPart.All, OfficeDrawing? lines = null) {
            bool onlyBelow = drawn == PowerPointDrawnPart.EffectsBelow;
            if (effects.IsNone || effects.FirstChild.IsNone) {
                if (!onlyBelow) target.AddDrawingForClippedRendering(body, 0D, 0D, null);
                return;
            }

            double softness = MapEffectLength(effects.Child(D, "softEdge"), "rad", context);
            if (softness > 0D && onlyBelow && source is PowerPointGroupShape) {
                AddUnsupportedShapeDiagnostic(context.Diagnostics, source, "Rendered a PowerPoint group without its soft edges.", OfficeConversionLossKind.Approximation);
            } else if (softness > 0D && body.Elements.Count > 0) {
                // The edge is half transparent well inside the shape and gone at its outline.
                var softened = new OfficeDrawing(body.Width, body.Height);
                OfficeDrawingEffects.AddSoftened(softened, body, softness * 0.85D, softness / 3D, context.CancellationToken);
                body = softened;
            }
            OfficeDrawing silhouette = body;
            if (text != null) silhouette = new OfficeDrawing(body.Width, body.Height).AddDrawingForClippedRendering(body, 0D, 0D, null).AddDrawingForClippedRendering(text, 0D, 0D, null);

            if (drawn != PowerPointDrawnPart.Body && ResolveShadow(effects.Child(D, "outerShdw"), placeholder, source, context) is { } shadow)
                OfficeDrawingEffects.AddHalo(target, silhouette, shadow.Place(width, height, rotation), 0D, shadow.Blur / 3D,
                    OfficeColor.FromRgb(shadow.Color.R, shadow.Color.G, shadow.Color.B), shadow.Color.A / 255D, context.CancellationToken);
            if (drawn != PowerPointDrawnPart.Body && ResolveGlow(effects.Child(D, "glow"), placeholder, source, context) is { } glow)
                OfficeDrawingEffects.AddHalo(target, silhouette, OfficeTransform.Identity, glow.Radius / 2D, glow.Radius / 6D,
                    OfficeColor.FromRgb(glow.Color.R, glow.Color.G, glow.Color.B), glow.Color.A / 255D, context.CancellationToken);
            if (!onlyBelow) target.AddDrawingForClippedRendering(body, 0D, 0D, null);
            // Lines the caller draws itself still throw the shadow.
            if (lines != null) body = new OfficeDrawing(body.Width, body.Height).AddDrawingForClippedRendering(body, 0D, 0D, null).AddDrawingForClippedRendering(lines, 0D, 0D, null);
            if (!onlyBelow && body.Elements.Count > 0 && ResolveShadow(effects.Child(D, "innerShdw"), placeholder, source, context) is { } inner) {
                // An inner shadow names the side it lies on, so the silhouette that lets the light in moves the other way.
                inner.Distance = -inner.Distance;
                OfficeDrawingEffects.AddInnerShadow(target, body, inner.Place(width, height, rotation), inner.Blur / 3D,
                    OfficeColor.FromRgb(inner.Color.R, inner.Color.G, inner.Color.B), inner.Color.A / 255D, context.CancellationToken);
            }
            ReportMissingEffects(effects, source, context);
        }

        /// <summary>The raised edge that a shape shows from the front. Reports what else its depth, light and material would change.</summary>
        private static OfficeBevel? ResolveBevel(PowerPointShape shape, PowerPointShapePaintContext context) {
            OfficeXmlNode depth = shape.DepthForExport();
            if (depth.IsNone) return null;
            OfficeXmlNode edge = depth.Child(D, "bevelT"), scene = depth.Parent.Child(D, "scene3d"), light = scene.Child(D, "lightRig"), camera = scene.Child(D, "camera");
            double width = PowerPointUnits.ToPoints(edge.Int64Attribute("w") ?? 76200L) * context.ScaleX, height = PowerPointUnits.ToPoints(edge.Int64Attribute("h") ?? 76200L) * context.ScaleX;
            OfficeBevel? bevel = edge.IsNone || width <= 0D || height <= 0D ? null : new OfficeBevel(edge.Attribute("prst") ?? "circle", width, height);
            if ((depth.Int64Attribute("extrusionH") ?? 0L) > 0L || (camera.Attribute("prst") ?? "orthographicFront") != "orthographicFront" || !camera.Child(D, "rot").IsNone)
                Report("Rendered a PowerPoint shape from the front, without its depth.");
            if (bevel != null && (!bevel.IsKnown || (depth.Attribute("prstMaterial") ?? "warmMatte") != "warmMatte" || (light.Attribute("rig") ?? "threePt") != "threePt"
                || (light.Attribute("dir") ?? "t") != "t" || !light.Child(D, "rot").IsNone || context.HasTransformedAncestor))
                Report("Rendered the bevel of a PowerPoint shape with the basic profile, light and material.");
            return bevel;

            void Report(string message) => AddUnsupportedShapeDiagnostic(context.Diagnostics, shape, message, OfficeConversionLossKind.Approximation);
        }

        private static void ReportMissingEffects(OfficeXmlNode effects, PowerPointShape source, PowerPointShapePaintContext context) {
            foreach (string name in new[] { "reflection", "blur", "fillOverlay", "prstShdw" }) {
                if (!effects.Child(D, name).IsNone)
                    AddUnsupportedShapeDiagnostic(context.Diagnostics, source, "Rendered a PowerPoint shape without its '" + name + "' effect.", OfficeConversionLossKind.Approximation);
            }
        }

        private static double MapEffectLength(OfficeXmlNode effect, string name, PowerPointShapePaintContext context) =>
            PowerPointUnits.ToPoints(effect.Int64Attribute(name) ?? 0L) * context.ScaleX;

        private static (OfficeColor Color, double Radius)? ResolveGlow(OfficeXmlNode glow, OfficeXmlNode placeholder, PowerPointShape source, PowerPointShapePaintContext context) {
            double radius = MapEffectLength(glow, "rad", context);
            return radius > 0D && ResolveEffectColor(glow, placeholder, source) is { A: > 0 } color ? (color, radius) : null;
        }

        private static ShapeShadow? ResolveShadow(OfficeXmlNode shadow, OfficeXmlNode placeholder, PowerPointShape source, PowerPointShapePaintContext context) {
            if (shadow.IsNone || ResolveEffectColor(shadow, placeholder, source) is not { A: > 0 } color) return null;
            double Share(string name) => (OfficeDrawingColorTransforms.ParsePercentage(shadow.Attribute(name)) ?? 100000) / 100000D;
            double Slope(string name) => Math.Tan((shadow.Int32Attribute(name) ?? 0) / DrawingMlAngleUnitsPerDegree * Math.PI / 180D);
            var result = new ShapeShadow {
                Color = color, Distance = MapEffectLength(shadow, "dist", context), Blur = MapEffectLength(shadow, "blurRad", context),
                Direction = (shadow.Int32Attribute("dir") ?? 0) / DrawingMlAngleUnitsPerDegree, ScaleX = Share("sx"), ScaleY = Share("sy"),
                SlopeX = Slope("kx"), SlopeY = Slope("ky"), Alignment = shadow.Attribute("algn") ?? "b", TurnsWithShape = shadow.BooleanAttribute("rotWithShape") != false
            };
            return result.IsPlain && result.Distance <= 0D && result.Blur <= 0D ? null : result;
        }

        private static OfficeColor? ResolveEffectColor(OfficeXmlNode effect, OfficeXmlNode placeholder, PowerPointShape source) =>
            OfficeXmlThemeColors.ResolveColor(effect, source.OwnerSlide == null ? default : GetSlideColorScheme(source.OwnerSlide), placeholder, GetSlideColorMap(source.OwnerSlide));

        private struct ShapeShadow {
            internal OfficeColor Color;
            internal double Distance, Direction, Blur, ScaleX, ScaleY, SlopeX, SlopeY;
            internal string Alignment;
            internal bool TurnsWithShape;

            /// <summary>Whether the shadow is only moved and blurred.</summary>
            internal bool IsPlain => ScaleX == 1D && ScaleY == 1D && SlopeX == 0D && SlopeY == 0D;

            internal (double X, double Y) Offset(double rotation) {
                double radians = (Direction + (TurnsWithShape ? rotation : 0D)) * Math.PI / 180D;
                return (Math.Cos(radians) * Distance, Math.Sin(radians) * Distance);
            }

            /// <summary>Moves what the turned shape paints to where its shadow falls. Scale and slope start from the aligned point of the frame.</summary>
            internal OfficeTransform Place(double width, double height, double rotation) {
                (double x, double y) = Offset(rotation);
                OfficeTransform move = OfficeTransform.Translate(x, y);
                if (IsPlain) return move;
                (double anchorX, double anchorY) = PowerPointBackgroundTiles.Anchor(Alignment, width, height);
                OfficeTransform shear = OfficeTransform.Translate(-anchorX, -anchorY)
                    .Then(new OfficeTransform(ScaleX, SlopeY, SlopeX, ScaleY, 0D, 0D)).Then(OfficeTransform.Translate(anchorX, anchorY));
                if (TurnsWithShape && rotation != 0D)
                    shear = OfficeTransform.RotateDegrees(-rotation, width / 2D, height / 2D).Then(shear).Then(OfficeTransform.RotateDegrees(rotation, width / 2D, height / 2D));
                return shear.Then(move);
            }
        }
    }
}
