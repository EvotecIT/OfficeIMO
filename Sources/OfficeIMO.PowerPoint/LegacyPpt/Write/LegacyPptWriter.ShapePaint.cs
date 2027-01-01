using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using OfficeIMO.PowerPoint.OpenXml;
using static OfficeIMO.PowerPoint.LegacyPpt.Write.LegacyPptWriterXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    // The fills, outlines and shadows a shape shows, for a save that accepted losing how they were made.
    internal static partial class LegacyPptWriter {
        private const ushort FreeformShapeType = 0;
        private const int PatternTilePixels = 64;
        private const uint FillTexture = 2U, FillPicture = 3U;
        private const uint FillVisible = 0x00100010U, FillTurnsWithShape = 0x00200020U, FillKeepsDirection = 0x00200000U;

        /// <summary>
        /// Stores the image of a picture or pattern fill, and of a gradient the format can't describe. A fill that can't be
        /// stored is reported and left out.
        /// </summary>
        private static void AddFillPicture(LegacyPptWriterPictureCatalog catalog, PowerPointShape shape) {
            if (shape is not (PowerPointTextBox or PowerPointAutoShape)) return;
            if (TryAddShapeLook(catalog, shape)) return;
            OfficeXmlNode fill = shape.FillForExport(out PowerPointPartRef owner, out OfficeXmlNode group, out OfficeXmlNode placeholder);
            byte[]? bytes = null;
            string contentType = "image/png";
            uint fillType = FillPicture;
            double opacity = 1D;
            string? reason = null;
            if (fill.Is(LegacyPptXml.A, "pattFill")) {
                bytes = PowerPointSlideImageRenderer.CreatePatternTile(shape, fill, placeholder, PatternTilePixels);
                fillType = FillTexture;
            } else if (fill.Is(LegacyPptXml.A, "blipFill")) {
                if (group.IsNone && TryReadPlainPictureFill(fill, owner, out bytes, out string? plainType, out opacity)) contentType = plainType!;
                else {
                    // The drawn fill already has its opacity.
                    opacity = 1D;
                    TryPaintFill(shape, out bytes, out reason);
                }
            } else if (fill.Is(LegacyPptXml.A, "gradFill") && !TryReadGradientFill(shape, out _)) {
                TryPaintFill(shape, out bytes, out reason);
            } else {
                return;
            }
            if (bytes == null || !catalog.TryAddFill(shape, bytes, contentType, fillType, opacity, out reason)) {
                OmitOrRefuse(Legacy.PptFeature.ShapeStyles, "ppt-write-shape-style", reason ?? "The fill of a shape cannot be drawn as a picture.");
            }
        }

        /// <summary>
        /// Stores a picture the format can't show in a picture frame, because it is transparent, recolored or cut to an outline, as
        /// the fill of a shape with that outline.
        /// </summary>
        private static bool TryAddPictureAsFill(LegacyPptWriterPictureCatalog catalog, PowerPointImage picture) {
            OfficeXmlNode geometry = picture.GeometryPropertiesForExport(), fill = ShapeXml(picture).Child(LegacyPptXml.P, "blipFill");
            if (TryAddShapeLook(catalog, picture)) return true;
            bool rectangle = geometry.Child(LegacyPptXml.A, "custGeom").IsNone && (geometry.Child(LegacyPptXml.A, "prstGeom").Attribute("prst") ?? "rect") == "rect";
            bool recolored = fill.Child(LegacyPptXml.A, "blip").Children().ToList().Any(effect => !HasNoPictureEffect(effect)
                && effect.LocalName is not ("extLst" or "lum" or "grayscl" or "biLevel" or "clrChange" or "clrRepl"));
            if (rectangle && !recolored && TryReadPicture(picture, out _, out _, out _)) return false;
            string? contentType = "image/png";
            if (!TryReadPlainPictureFill(fill, picture.OwnerPartRef, out byte[]? bytes, out string? plainType, out double opacity)) {
                opacity = 1D;
                if (!TryPaintFill(picture, out bytes, out _)) return false;
            } else {
                contentType = plainType;
            }
            return catalog.TryAddFill(picture, bytes!, contentType!, FillPicture, opacity, out _);
        }

        private static ushort MapPictureShapeType(PowerPointImage picture) =>
            IsWrittenAsFreeform(picture) ? FreeformShapeType
            : PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(picture.GeometryPropertiesForExport().Child(LegacyPptXml.A, "prstGeom").Attribute("prst") ?? "rect",
                out OfficePresetShapeType preset) && OfficeArtPresetShapes.TryGetShapeType(preset, out ushort type) ? type : (ushort)1;

        // A picture stretched over the whole shape, unchanged but for its opacity, is stored as it is.
        private static bool TryReadPlainPictureFill(OfficeXmlNode fill, PowerPointPartRef owner, out byte[]? bytes, out string? contentType, out double opacity) {
            bytes = null;
            contentType = null;
            opacity = 1D;
            OfficeXmlNode blip = fill.Child(LegacyPptXml.A, "blip"), stretch = fill.Child(LegacyPptXml.A, "stretch");
            if (stretch.IsNone || HasAttributes(stretch.Child(LegacyPptXml.A, "fillRect"))
                || HasAttributes(fill.Child(LegacyPptXml.A, "srcRect"))) return false;
            foreach (OfficeXmlNode effect in blip.Children()) {
                if (effect.Is(LegacyPptXml.A, "alphaModFix")) opacity = Math.Max(0D, Math.Min(1D, (OfficeDrawingColorTransforms.ParsePercentage(effect.Attribute("amt")) ?? 100000) / 100000D));
                else if (!effect.Is(LegacyPptXml.A, "extLst")) return false;
            }
            if (blip.Attribute(LegacyPptXml.R, "embed") is not { Length: > 0 } id
                || !owner.TryGetRelationship(id, out PowerPointRelationship relationship) || relationship.TargetPart.IsNone) return false;
            PowerPointPartRef image = relationship.TargetPart;
            if (!TryReadPictureBytes(image.ContentType, () => image.ReadBytes(MaximumPictureBytes), out byte[] data, out contentType, out _)) return false;
            bytes = data;
            return true;
        }

        private static bool TryPaintFill(PowerPointShape shape, out byte[]? bytes, out string? reason) {
            bytes = null;
            (double width, double height) = FrameInPoints(shape);
            if (PowerPointSlideImageRenderer.CreateFillDrawing(shape, width, height, part => part.ReadBytes(MaximumPictureBytes)) is not { } drawing) {
                reason = "The fill of a shape cannot be drawn as a picture.";
                return false;
            }
            if (!TryRasterizeStaticVisual(drawing, "shape fill", out byte[] png, out reason)) return false;
            bytes = png;
            return true;
        }

        private static (double Width, double Height) FrameInPoints(PowerPointShape shape) {
            OfficeRect bounds = shape.GetInheritedBounds();
            return (bounds.Width.ToPoints(), bounds.Height.ToPoints());
        }

        /// <summary>The binary fill of a linear gradient the shape shows; other gradients are stored as pictures.</summary>
        private static bool TryReadGradientFill(PowerPointShape shape, out IReadOnlyList<LegacyPptWriterFoptProperty> properties) {
            OfficeXmlNode fill = shape.FillForExport(out _, out OfficeXmlNode group, out OfficeXmlNode placeholder);
            return TryReadGradientFill(group.IsNone ? fill : default, stop => shape.ResolveExportColor(stop, placeholder), out properties);
        }

        private static bool TryReadGradientFill(OfficeXmlNode fill, Func<OfficeXmlNode, OfficeColor?> resolveColor,
            out IReadOnlyList<LegacyPptWriterFoptProperty> properties) {
            properties = Array.Empty<LegacyPptWriterFoptProperty>();
            OfficeXmlNode linear = fill.Child(LegacyPptXml.A, "lin");
            if (!fill.Is(LegacyPptXml.A, "gradFill") || !fill.Child(LegacyPptXml.A, "path").IsNone) return false;
            var stops = new List<OfficeGradientStop>();
            foreach (OfficeXmlNode stop in fill.Child(LegacyPptXml.A, "gsLst").Children(LegacyPptXml.A, "gs").ToList().OrderBy(item => OfficeDrawingColorTransforms.ParsePercentage(item.Attribute("pos")) ?? 0)) {
                if (resolveColor(stop) is not OfficeColor color) return false;
                stops.Add(new OfficeGradientStop(Math.Max(0D, Math.Min(1D, (OfficeDrawingColorTransforms.ParsePercentage(stop.Attribute("pos")) ?? 0) / 100000D)), color));
            }
            var table = new OfficeArtPropertyTableWriter();
            if (!OfficeArtPaintWriter.TryAddLinearGradient(table, stops, (linear.Int("ang") ?? 0) / 60000D, linear.Bool("scaled") == true, fill.Bool("rotWithShape") != false)) return false;
            properties = ToFoptProperties(table);
            return true;
        }

        // The format has no gradients for lines and letters, so they get the average color.
        private static OfficeColor? ReadGradientLineColor(PowerPointShape shape) {
            OfficeXmlNode gradient = shape.OutlinePaintForExport(out OfficeXmlNode placeholder).Child(LegacyPptXml.A, "gradFill");
            return ReadAverageColor(gradient, stop => shape.ResolveExportColor(stop, placeholder));
        }

        internal static OfficeColor? ReadAverageColor(OfficeXmlNode gradient, Func<OfficeXmlNode, OfficeColor?> resolveColor) {
            var stops = new List<(double Position, OfficeColor Color)>();
            foreach (OfficeXmlNode stop in gradient.Child(LegacyPptXml.A, "gsLst").Children(LegacyPptXml.A, "gs")) {
                if (resolveColor(stop) is OfficeColor color) {
                    stops.Add((Math.Max(0D, Math.Min(1D, (OfficeDrawingColorTransforms.ParsePercentage(stop.Attribute("pos")) ?? 0) / 100000D)), color));
                }
            }
            if (stops.Count == 0) return null;
            stops = stops.OrderBy(static stop => stop.Position).ToList();
            double red = 0D, green = 0D, blue = 0D, alpha = 0D;
            for (int index = 0; index < stops.Count; index++) {
                // A stop colors half of the way to its neighbours, and all of the way to an end without one.
                double from = index == 0 ? 0D : (stops[index - 1].Position + stops[index].Position) / 2D;
                double to = index == stops.Count - 1 ? 1D : (stops[index].Position + stops[index + 1].Position) / 2D;
                double share = (to - from) * stops[index].Color.A;
                red += share * stops[index].Color.R;
                green += share * stops[index].Color.G;
                blue += share * stops[index].Color.B;
                alpha += share;
            }
            return alpha <= 0D ? stops[0].Color : OfficeColor.FromRgba(Channel(red / alpha), Channel(green / alpha), Channel(blue / alpha), Channel(alpha));

            static byte Channel(double value) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(value)));
        }

        private static uint FillFlags(OfficeXmlNode fill) =>
            FillVisible | (fill.Bool("rotWithShape") == false ? FillKeepsDirection : FillTurnsWithShape);

        /// <summary>Replaces what the shape's own properties gave with the gradient, picture and shadow the shape shows.</summary>
        private static void ApplyResolvedPaint(List<LegacyPptWriterFoptProperty> properties, PowerPointShape shape, LegacyPptWriterPictureCatalog? catalog) {
            if (shape is PowerPointGroupShape) return;
            if (catalog?.FindEffect(shape)?.HoldsPaint == true) {
                Replace(0x0180, 0x023F, new[] { new LegacyPptWriterFoptProperty(0x01BF, 0x00100000U), new LegacyPptWriterFoptProperty(0x01FF, 0x00080000U) });
                return;
            }
            if (catalog?.FindFill(shape) is { } picture) {
                Replace(0x0180, 0x01BF, new[] {
                    new LegacyPptWriterFoptProperty(0x0180, picture.FillType),
                    new LegacyPptWriterFoptProperty(0x0182, (uint)Math.Round(picture.Opacity * 65536D, MidpointRounding.AwayFromZero)),
                    new LegacyPptWriterFoptProperty(0x4186, picture.StoreIndex),
                    // A picture turns with its frame, whatever the fill behind it does.
                    new LegacyPptWriterFoptProperty(0x01BF, FillFlags(shape is PowerPointImage ? default : shape.FillForExport(out _, out _, out _)))
                });
            } else if (shape is PowerPointTextBox or PowerPointAutoShape && TryReadGradientFill(shape, out IReadOnlyList<LegacyPptWriterFoptProperty> gradient)) {
                Replace(0x0180, 0x01BF, gradient);
            }
            AddMissingPaint(properties, shape);
            // Soft edges take the line with them, so it is part of the picture.
            if (catalog?.FindFill(shape)?.HoldsLine == true) Replace(0x01C0, 0x01FF, new[] { new LegacyPptWriterFoptProperty(0x01FF, 0x00080000U) });
            if (catalog?.FindEffect(shape) != null) Replace(0x0200, 0x023F, Array.Empty<LegacyPptWriterFoptProperty>());
            else if (ReadResolvedShadow(shape, catalog) is { } shadow) Replace(0x0200, 0x023F, shadow);

            void Replace(ushort first, ushort last, IReadOnlyList<LegacyPptWriterFoptProperty> values) {
                properties.RemoveAll(property => property.PropertyId >= first && property.PropertyId <= last);
                properties.AddRange(values);
            }
        }

        /// <summary>States that a shape has no fill or line. Without that, PowerPoint gives it a white fill and a black line.</summary>
        private static void AddMissingPaint(List<LegacyPptWriterFoptProperty> properties, PowerPointShape shape) {
            if (shape is PowerPointGroupShape) return;
            if (properties.All(property => property.PropertyId != 0x01BF) && shape.FillForExport(out _, out _, out _) is var fill && (fill.IsNone || fill.Is(LegacyPptXml.A, "noFill"))) {
                properties.Add(new LegacyPptWriterFoptProperty(0x01BF, 0x00100000U));
            }
            if (properties.All(property => property.PropertyId != 0x01FF) && shape.OutlinePaintForExport(out _) is var line && (line.IsNone || !line.Child(LegacyPptXml.A, "noFill").IsNone)) {
                properties.Add(new LegacyPptWriterFoptProperty(0x01FF, 0x00080000U));
            }
        }

        /// <summary>
        /// The outer shadow the shape shows: its own, or that of its placeholder, its theme style or the group around it. The
        /// format's plain shadow has no scale, so one close to the size of the shape keeps its place and any other is left out.
        /// </summary>
        private static IReadOnlyList<LegacyPptWriterFoptProperty>? ReadResolvedShadow(PowerPointShape shape, LegacyPptWriterPictureCatalog? catalog) {
            OfficeXmlNode shadow = shape.EffectsForExport(out OfficeXmlNode placeholder).Child(LegacyPptXml.A, "outerShdw");
            OfficeXmlNode group = default;
            for (OfficeXmlNode parent = shape.XmlElement.Parent; shadow.IsNone && !parent.IsNone; parent = parent.Parent) {
                if (!parent.Is(LegacyPptXml.P, "grpSp")) continue;
                // The picture below the group shows the shadow of all its shapes.
                if (parent.IsAttached && catalog?.FindEffect(ElementPath(shape.OwnerPartRef.Name, parent)) != null) return null;
                group = parent.Child(LegacyPptXml.P, "grpSpPr");
                shadow = group.Child(LegacyPptXml.A, "effectLst").Child(LegacyPptXml.A, "outerShdw");
            }
            if (shadow.IsNone || shape.ResolveExportColor(shadow, placeholder) is not { A: > 0 } color) return null;
            double Share(string name) => (OfficeDrawingColorTransforms.ParsePercentage(shadow.Attribute(name)) ?? 100000) / 100000D;
            double scaleX = Share("sx"), scaleY = Share("sy");
            if (!group.IsNone && (scaleX != 1D || scaleY != 1D)) {
                // It grows from a point of the group, so every shape in it would need its own offset.
                OmitOrRefuse(Legacy.PptFeature.ShapeStyles, "ppt-write-shape-style", "The scaled shadow of a group has no classic OfficeArt equivalent.");
                return null;
            }
            if (!IsPlainShadow(shadow)) return null;

            double distance = shadow.Long("dist") ?? 0L, blur = Math.Max(0L, Math.Min(int.MaxValue, shadow.Long("blurRad") ?? 0L));
            double direction = (shadow.Int("dir") ?? 0) / 60000D * Math.PI / 180D;
            double rotation = group.IsNone ? shape.Rotation ?? 0D : (group.Child(LegacyPptXml.A, "xfrm").Int("rot") ?? 0) / 60000D;
            double turn = (shadow.Bool("rotWithShape") == false ? 0D : rotation) * Math.PI / 180D;
            // A scaled shadow grows from the aligned point of the frame, which moves its middle.
            OfficeRect bounds = shape.GetInheritedBounds();
            double width = bounds.Width.ToEmus(), height = bounds.Height.ToEmus();
            (double anchorX, double anchorY) = PowerPointBackgroundTiles.Anchor(shadow.Attribute("algn") ?? "b", width, height);
            double x = Math.Cos(direction) * distance + (scaleX - 1D) * (width / 2D - anchorX);
            double y = Math.Sin(direction) * distance + (scaleY - 1D) * (height / 2D - anchorY);
            double offsetX = x * Math.Cos(turn) - y * Math.Sin(turn), offsetY = x * Math.Sin(turn) + y * Math.Cos(turn);
            if (!(Math.Abs(offsetX) < int.MaxValue && Math.Abs(offsetY) < int.MaxValue)) return null;
            var table = new OfficeArtPropertyTableWriter();
            OfficeArtPaintWriter.AddShadow(table, color, offsetX, offsetY, blur);
            return ToFoptProperties(table);
        }

        /// <summary>
        /// Whether the shape is written as a freeform: the format draws its preset in another way or, in a save that accepted loss, it is
        /// one, or the format has no such preset or can't store how it was adjusted.
        /// </summary>
        private static bool IsWrittenAsFreeform(PowerPointShape shape) {
            if (shape is not (PowerPointTextBox or PowerPointAutoShape or PowerPointConnector or PowerPointImage)) return false;
            OfficeXmlNode geometry = shape.GeometryPropertiesForExport();
            if (!OmitsLoss) {
                // The format's own trapezoid stands on its head, and its arc fills the whole frame.
                OfficeXmlNode own = ShapeXml(shape).Child(LegacyPptXml.P, "spPr").Child(LegacyPptXml.A, "prstGeom");
                return own.Attribute("prst") is "trapezoid" or "arc" && own.Child(LegacyPptXml.A, "avLst").FirstChild.IsNone && TryReadFreeform(shape, out _);
            }
            string? token = geometry.Child(LegacyPptXml.A, "prstGeom").Attribute("prst");
            if (geometry.Child(LegacyPptXml.A, "custGeom").IsNone) {
                if (token == null) return false;
                if (PowerPointOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficePresetShapeType preset)
                    && OfficeArtPresetShapes.TryGetShapeType(preset, out ushort type)
                    && (shape is PowerPointConnector || !OfficeArtPresetShapes.IsConnector(type))
                    && TryReadShapeGeometry(shape, type, out _, out _)) return false;
            }
            return TryReadFreeform(shape, out _);
        }

        /// <summary>The binary paths of the outline a shape shows.</summary>
        private static bool TryReadFreeform(PowerPointShape shape, out IReadOnlyList<LegacyPptWriterFoptProperty> properties) {
            properties = Array.Empty<LegacyPptWriterFoptProperty>();
            (double width, double height) = FrameInPoints(shape);
            if (!PowerPointSlideImageRenderer.TryCreateShapeGeometry(shape, width, height, out OfficePresetGeometry? geometry)) return false;
            var table = new OfficeArtPropertyTableWriter();
            if (!OfficeArtPathWriter.TryAdd(table, geometry!, width, height, shape is PowerPointTextBox)) return false;
            properties = ToFoptProperties(table);
            return true;
        }

        private static LegacyPptWriterFoptProperty[] ToFoptProperties(OfficeArtPropertyTableWriter table) =>
            table.Properties.Select(static property => new LegacyPptWriterFoptProperty(property.Id, property.Value, property.Data)).ToArray();

        /// <summary>A fill stored as an image.</summary>
        internal sealed class LegacyPptWriterFillPicture {
            internal LegacyPptWriterFillPicture(uint storeIndex, uint fillType, double opacity, bool holdsLine) {
                StoreIndex = storeIndex;
                FillType = fillType;
                Opacity = opacity;
                HoldsLine = holdsLine;
            }

            internal uint StoreIndex { get; }
            internal uint FillType { get; }
            internal double Opacity { get; }

            /// <summary>Whether the image shows the line of the shape too.</summary>
            internal bool HoldsLine { get; }
        }
    }
}
