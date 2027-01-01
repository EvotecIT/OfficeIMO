using OfficeIMO.Drawing;
using OfficeIMO.Drawing.Binary;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using static OfficeIMO.PowerPoint.LegacyPpt.Write.LegacyPptWriterXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    /// <summary>
    /// Effects the format has no property for, in a save that accepted loss. A glow and a scaled or slanted shadow become a picture
    /// below the shape; soft edges and an inner shadow become the picture that fills it.
    /// </summary>
    internal static partial class LegacyPptWriter {
        private static double ShadowShare(OfficeXmlNode shadow, string name) =>
            (OfficeDrawingColorTransforms.ParsePercentage(shadow.Attribute(name)) ?? 100000) / 100000D;

        // A shadow close to the size of the shape can be stored as a property.
        private static bool IsPlainShadow(OfficeXmlNode shadow, double tolerance = 0.25D) =>
            Math.Abs(ShadowShare(shadow, "sx") - 1D) <= tolerance && Math.Abs(ShadowShare(shadow, "sy") - 1D) <= tolerance
            && (shadow.Int("kx") ?? 0) == 0 && (shadow.Int("ky") ?? 0) == 0;

        // The picture would stay on the slide while an animation hides or moves the shape.
        private static HashSet<uint> ReadAnimatedShapeIds(PowerPointSlide slide) =>
            new(slide.PartRef.Root.Child(LegacyPptXml.P, "timing").Descendants(LegacyPptXml.P, "spTgt")
                .Select(target => uint.TryParse(target.Attribute("spid"), out uint id) ? id : 0U));

        private static void AddEffectPicture(LegacyPptWriterPictureCatalog catalog, PowerPointShape shape, HashSet<uint> animated) {
            if (shape is not (PowerPointGroupShape or PowerPointTextBox or PowerPointAutoShape or PowerPointConnector or PowerPointImage)
                || shape.Hidden || IsAnimated(shape, animated)) return;
            OfficeXmlNode effects = shape is PowerPointGroupShape ? shape.XmlElement.Child(LegacyPptXml.P, "grpSpPr").Child(LegacyPptXml.A, "effectLst") : shape.EffectsForExport(out _);
            OfficeXmlNode shadow = effects.Child(LegacyPptXml.A, "outerShdw");
            double glow = (effects.Child(LegacyPptXml.A, "glow").Long("rad") ?? 0L) / 12700D;
            bool plain = shadow.IsNone || IsPlainShadow(shadow, shape is PowerPointGroupShape ? 0D : 0.02D);
            bool softGroup = IsSoftGroup(shape, effects), letters = HasLetterEffects(shape), gradientLine = HasWideGradientLine(shape);
            if (glow <= 0D && plain && !softGroup && !letters && !gradientLine) return;

            OfficeRect bounds = shape.GetInheritedBounds();
            (double width, double height, double scaleX, double scaleY) = FrameOnSlide(shape);
            // Room for the largest the effect can be. What stays empty is cut off again.
            double reach = Math.Max(1D, Math.Max(Math.Abs(ShadowShare(shadow, "sx")), Math.Abs(ShadowShare(shadow, "sy")))) + Slope("kx") + Slope("ky");
            double margin = (letters || gradientLine ? WideMargin : 10D) + glow * 2D * scaleX + ((shadow.Long("dist") ?? 0L) + (shadow.Long("blurRad") ?? 0L) * 2D) / 12700D * scaleX + Math.Max(width, height) * Math.Min(4D, reach) / 2D;
            Store(softGroup ? PowerPointDrawnPart.All : gradientLine ? PowerPointDrawnPart.AllButText : PowerPointDrawnPart.EffectsBelow);
            // The text of the format would cover the inner half of these outlines.
            if (letters) Store(PowerPointDrawnPart.OutlinedLetters);

            void Store(PowerPointDrawnPart part) {
                if (PowerPointSlideImageRenderer.CreatePartDrawing(shape, width, height, part, MaximumPictureBytes) is not { Elements.Count: > 0 } drawing) return;
                var canvas = new OfficeDrawing(width + margin * 2D, height + margin * 2D).AddDrawingForClippedRendering(drawing, margin, margin, null);
                if (!TryRasterizeStaticVisual(canvas, "shape effect", out byte[] png, out _) || OfficeRasterImage.Load(png) is not { } image
                    || CropToPaint(image, out int left, out int top) is not { } cropped) return;
                double perPixel = canvas.Width / image.Width;
                catalog.TryAddEffect(shape, cropped.ToBytes(OfficeImageExportFormat.Png), new OfficeRect(
                    OfficeLength.Points(bounds.Left.ToPoints() + (left * perPixel - margin) / scaleX), OfficeLength.Points(bounds.Top.ToPoints() + (top * perPixel - margin) / scaleY),
                    OfficeLength.Points(cropped.Width * perPixel / scaleX), OfficeLength.Points(cropped.Height * perPixel / scaleY)),
                    replacesShape: softGroup, holdsPaint: gradientLine, liesInFront: part == PowerPointDrawnPart.OutlinedLetters);
            }

            double Slope(string name) => Math.Abs(Math.Tan((shadow.Int(name) ?? 0) / 60000D * Math.PI / 180D));
        }

        // Room for lines and for the outlines and effects of letters, which can also lie outside the frame of their shape.
        private const double WideMargin = 72D;

        // A line of a shape has one color in the format. On a line this wide that shows, so a picture below the shape shows its fill and line.
        private static bool HasWideGradientLine(PowerPointShape shape) =>
            shape is PowerPointTextBox or PowerPointAutoShape && !PowerPointSlideImageRenderer.IsLineShape(shape)
            && shape.OutlinePaintForExport(out _).Child(LegacyPptXml.A, "gradFill").Exists
            && shape.OutlinesForExport().Select(static outline => outline.Long("w")).FirstOrDefault(static width => width.HasValue) is >= 3L * 12700L and <= 144L * 12700L;

        // The soft edges of a group fade all its shapes together, so the group becomes a picture. Objects with content of their own and links stay.
        private static bool IsSoftGroup(PowerPointShape shape, OfficeXmlNode effects) =>
            shape is PowerPointGroupShape && (effects.Child(LegacyPptXml.A, "softEdge").Long("rad") ?? 0L) > 0L
            && !shape.XmlElement.Descendants(LegacyPptXml.P, "graphicFrame").Any()
            && !shape.XmlElement.Descendants(LegacyPptXml.A, "hlinkClick").Any() && !shape.XmlElement.Descendants(LegacyPptXml.A, "hlinkHover").Any()
            && !shape.XmlElement.Descendants(LegacyPptXml.A, "hlinkMouseOver").Any()
            && !shape.XmlElement.Descendants(LegacyPptXml.A, "videoFile").Any() && !shape.XmlElement.Descendants(LegacyPptXml.A, "audioFile").Any();

        // Binary letters have one color and no effects. Without a fill in between, a picture below them shows their shadows and glows, and one in front their outlines.
        private static bool HasLetterEffects(PowerPointShape shape) =>
            shape is PowerPointTextBox textBox && !IsLayoutPrompt(textBox)
            && shape.FillForExport(out _, out _, out _) is var fill && (fill.IsNone || fill.Is(LegacyPptXml.A, "noFill"))
            && textBox.Paragraphs.Any(paragraph => paragraph.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text)
                && PowerPointEffectiveRunStyleResolver.TryResolveTextPaintForExport(run, paragraph, textBox, out _, out OfficeXmlNode line, out OfficeXmlNode effects, out _)
                && (line.Exists && line.Child(LegacyPptXml.A, "noFill").IsNone && line.FirstChild.Exists || effects.Exists && effects.FirstChild.Exists)));

        // Groups can show their shapes larger or smaller than the units the shapes are measured in.
        private static (double Width, double Height, double ScaleX, double ScaleY) FrameOnSlide(PowerPointShape shape) {
            (double width, double height) = FrameInPoints(shape);
            PowerPointShapePaintContext context = PowerPointSlideImageRenderer.CreatePaintContext(shape, 0D, 0D, new List<OfficeDiagnostic>(), _ => null, default);
            return (width * context.ScaleX, height * context.ScaleY, context.ScaleX, context.ScaleY);
        }

        // The ids of a slide end at 1,024, and a shape can need two more for its effects. A table needs one for each cell and border.
        private static bool HasIdsForEffects(IReadOnlyList<PowerPointShape> shapes) {
            int count = 2;
            foreach (PowerPointShape shape in shapes) {
                count += shape is PowerPointTable table && TryReadTableGrid(table, out TableGrid? grid, out _) ? 1 + grid!.Cells.Count + grid.Edges.Count : 3;
                if (count > 1024) return false;
            }
            return true;
        }

        private static bool IsAnimated(PowerPointShape shape, HashSet<uint> animated) {
            // Animations name the shapes of their slide, whose ids the layout can use again.
            if (animated.Count == 0 || IsLayoutShape(shape)) return false;
            // The picture of a group shows the effects of all its shapes.
            if (shape is PowerPointGroupShape && shape.XmlElement.Descendants(LegacyPptXml.P, "cNvPr")
                    .Any(properties => uint.TryParse(properties.Attribute("id"), out uint child) && animated.Contains(child))) return true;
            for (OfficeXmlNode node = shape.XmlElement; !node.IsNone; node = node.Parent) {
                foreach (OfficeXmlNode child in node.Children()) {
                    if (child.Child(LegacyPptXml.P, "cNvPr") is { IsNone: false } properties
                        && uint.TryParse(properties.Attribute("id"), out uint id) && child.LocalName.StartsWith("nv", StringComparison.Ordinal) && animated.Contains(id)) return true;
                }
            }
            return false;
        }

        private static OfficeRasterImage? CropToPaint(OfficeRasterImage image, out int left, out int top) {
            left = image.Width;
            top = image.Height;
            int right = -1, bottom = -1;
            for (int y = 0; y < image.Height; y++) {
                for (int x = 0; x < image.Width; x++) {
                    if (image.GetPixel(x, y).A == 0) continue;
                    left = Math.Min(left, x);
                    right = Math.Max(right, x);
                    top = Math.Min(top, y);
                    bottom = y;
                }
            }
            if (right < 0) return null;
            var result = new OfficeRasterImage(right - left + 1, bottom - top + 1);
            for (int y = 0; y < result.Height; y++) {
                for (int x = 0; x < result.Width; x++) result.SetPixel(x, y, image.GetPixel(left + x, top + y));
            }
            return result;
        }

        /// <summary>
        /// Stores a shape with soft edges, an inner shadow, or the lighter and darker parts of a freeform, as the picture that fills it.
        /// Returns false for any other.
        /// </summary>
        private static bool TryAddShapeLook(LegacyPptWriterPictureCatalog catalog, PowerPointShape shape) {
            OfficeXmlNode effects = shape.EffectsForExport(out _);
            bool soft = (effects.Child(LegacyPptXml.A, "softEdge").Long("rad") ?? 0L) > 0L;
            (double width, double height, _, _) = FrameOnSlide(shape);
            if (!soft && effects.Child(LegacyPptXml.A, "innerShdw").IsNone && !HasTonedParts()) return false;
            if (!(width > 0D && height > 0D)
                || PowerPointSlideImageRenderer.CreatePartDrawing(shape, width, height, PowerPointDrawnPart.Body, MaximumPictureBytes) is not { Elements.Count: > 0 } look) return false;
            var framed = new OfficeDrawing(width, height).AddDrawingForClippedRendering(look, 0D, 0D, null);
            return TryRasterizeStaticVisual(framed, "shape", out byte[] png, out _)
                && catalog.TryAddFill(shape, png, "image/png", FillPicture, 1D, out _, holdsLine: soft);

            // A preset of the format gets its tones from the application that shows it. All parts of a freeform have the same fill.
            bool HasTonedParts() => IsWrittenAsFreeform(shape)
                && PowerPointSlideImageRenderer.TryCreateShapeGeometry(shape, width, height, out OfficePresetGeometry? geometry)
                && geometry!.Parts.Any(static part => part.Fill is not (OfficePresetPartFill.Normal or OfficePresetPartFill.None))
                && (shape is PowerPointImage || shape.FillForExport(out _, out _, out _) is { IsNone: false } fill && !fill.Is(LegacyPptXml.A, "noFill"));
        }

        private static void AddEffectPictureRecord(List<byte[]> records, PowerPointShape shape, ref uint nextShapeId, LegacyPptWriterPictureCatalog? catalog, bool inFront = false) {
            if ((inFront ? catalog?.FindLetters(shape) : catalog?.FindEffect(shape)) is not { } effect) return;
            bool isGroupChild = IsGroupChild(shape);
            var properties = new List<LegacyPptWriterFoptProperty> { new(0x4104, effect.StoreIndex), new(0x01BF, 0x00100000U), new(0x01FF, 0x00080000U) };
            if (effect.ReplacesShape && TryReadShapeMetadataForWrite(title: null, decorative: false, shape.Name, shape.AltText, out IReadOnlyList<LegacyPptWriterFoptProperty> metadata, out _)) {
                properties.AddRange(metadata);
            }
            var fsp = new byte[8];
            WriteUInt32(fsp, 0, nextShapeId++);
            WriteUInt32(fsp, 4, 0x00000A00U | (isGroupChild ? 1U << 1 : 0U));
            records.Add(BuildContainer(OfficeArtSpContainer, instance: 0, new List<byte[]> {
                BuildRecord(version: 2, 75, OfficeArtFsp, fsp),
                BuildFoptRecord(properties),
                BuildAnchor(effect.Bounds, isGroupChild)
            }));
        }

        /// <summary>An image that lies below or in front of a shape, with its place among the shapes around it.</summary>
        internal sealed class LegacyPptWriterEffectPicture {
            internal LegacyPptWriterEffectPicture(uint storeIndex, OfficeRect bounds, bool replacesShape, bool holdsPaint) {
                ReplacesShape = replacesShape;
                HoldsPaint = holdsPaint;
                StoreIndex = storeIndex;
                Bounds = bounds;
            }

            internal uint StoreIndex { get; }
            internal OfficeRect Bounds { get; }

            /// <summary>Whether the image shows the shape too, which is not written then.</summary>
            internal bool ReplacesShape { get; }

            /// <summary>Whether the image shows the fill and line of the shape, which only keeps its text then.</summary>
            internal bool HoldsPaint { get; }
        }
    }
}
