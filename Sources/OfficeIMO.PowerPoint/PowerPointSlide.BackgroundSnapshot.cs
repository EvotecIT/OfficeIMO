using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        /// Returns a detached snapshot of the slide background fill that exporters can consume without Open XML coupling.
        /// </summary>
        /// <param name="maxImageBytes">Largest background image to read, in bytes; 0 reads it whatever its size.</param>
        public PowerPointSlideBackground GetBackground(int maxImageBytes = default) {
            ArgumentOutOfRangeException.ThrowIfNegative(maxImageBytes);
            return GetBackgroundCore(maxImageBytes == 0 ? null : maxImageBytes);
        }

        /// <summary>Has the caller read the picture, only when the background contains one, so that it can count it.</summary>
        internal PowerPointSlideBackground GetBackground(Func<PowerPointPartRef, byte[]> readImage, Func<byte[], OfficePictureColorEffects, byte[]?> recolor) {
            ArgumentNullException.ThrowIfNull(readImage);
            return GetBackgroundCore(maximumImageBytes: null, readImage, recolor: recolor);
        }

        /// <summary>Resolves fill colors for semantic exporters without opening or copying image part streams.</summary>
        internal PowerPointSlideBackground GetBackgroundColors() => GetBackgroundCore(maximumImageBytes: null, includeImageData: false);

        private PowerPointSlideBackground GetBackgroundCore(int? maximumImageBytes, Func<PowerPointPartRef, byte[]>? readImage = null, bool includeImageData = true,
            Func<byte[], OfficePictureColorEffects, byte[]?>? recolor = null) {
            PowerPointPartRef slide = PartRef;
            PowerPointPartRef layout = slide.RelatedPart(PowerPointPartRef.SlideLayoutRelationshipType);
            PowerPointPartRef master = layout.RelatedPart(PowerPointPartRef.SlideMasterRelationshipType);
            OfficeXmlNode slideBackground = BackgroundOf(slide);
            OfficeXmlNode layoutBackground = BackgroundOf(layout);
            OfficeXmlNode masterBackground = BackgroundOf(master);
            OfficeXmlNode properties;
            PowerPointPartRef owner;
            if (DefinesBackground(slideBackground)) {
                properties = slideBackground.Child(OfficeXmlNamespaces.PresentationML, "bgPr");
                owner = slide;
            } else if (DefinesBackground(layoutBackground)) {
                properties = layoutBackground.Child(OfficeXmlNamespaces.PresentationML, "bgPr");
                owner = layout;
            } else {
                properties = masterBackground.Child(OfficeXmlNamespaces.PresentationML, "bgPr");
                owner = master;
            }

            if (properties.FirstChild.IsNone) {
                OfficeXmlNode reference = slideBackground.Child(OfficeXmlNamespaces.PresentationML, "bgRef");
                if (reference.IsNone) reference = layoutBackground.Child(OfficeXmlNamespaces.PresentationML, "bgRef");
                if (reference.IsNone) reference = masterBackground.Child(OfficeXmlNamespaces.PresentationML, "bgRef");
                return reference.IsNone
                    ? PowerPointSlideBackground.None()
                    : GetBackgroundStyleReference(reference, PowerPointThemeScope.For(slide));
            }

            const int drawing = OfficeXmlNamespaces.DrawingML;
            if (properties.Child(drawing, "noFill").Exists) return PowerPointSlideBackground.None();

            OfficeXmlNode solid = properties.Child(drawing, "solidFill");
            if (solid.Exists) {
                PowerPointThemeScope scope = PowerPointThemeScope.For(slide);
                OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(solid, scope.ColorScheme, colorMap: scope.ColorMap);
                if (color.HasValue) return PowerPointSlideBackground.SolidColor(color.Value);
            }

            OfficeXmlNode picture = properties.Child(drawing, "blipFill");
            if (picture.Exists) {
                return includeImageData
                    ? GetBackgroundImage(picture, owner, readImage ?? (part => part.ReadBytes(maximumImageBytes)), recolor)
                    : PowerPointSlideBackground.None();
            }

            OfficeXmlNode gradient = properties.Child(drawing, "gradFill");
            return gradient.Exists
                ? GetBackgroundGradient(gradient, PowerPointThemeScope.For(slide))
                : PowerPointSlideBackground.Unsupported("The slide background fill type is not currently supported by OfficeIMO exporters.");
        }

        private static OfficeXmlNode BackgroundOf(PowerPointPartRef part) =>
            part.Root.Child(OfficeXmlNamespaces.PresentationML, "cSld").Child(OfficeXmlNamespaces.PresentationML, "bg");

        private static bool DefinesBackground(OfficeXmlNode background) =>
            background.Child(OfficeXmlNamespaces.PresentationML, "bgRef").Exists
            || background.Child(OfficeXmlNamespaces.PresentationML, "bgPr").FirstChild.Exists;

        private static PowerPointSlideBackground GetBackgroundStyleReference(OfficeXmlNode reference, PowerPointThemeScope scope) {
            if (scope.FormatScheme.IsNone) {
                return PowerPointSlideBackground.Unsupported("The slide background references a theme background style but no theme format scheme could be resolved.");
            }

            OfficeXmlNode fill = ResolveThemeBackgroundFill(scope.FormatScheme, reference.UInt32Attribute("idx"));
            if (fill.IsNone) {
                return PowerPointSlideBackground.Unsupported("The slide background references a theme background style that could not be resolved.");
            }

            const int drawing = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode solid = fill.Is(drawing, "solidFill") ? fill : fill.Child(drawing, "solidFill");
            OfficeColor? color = OfficeOpenXmlThemeColorResolver.ResolveColor(solid, scope.ColorScheme, reference, scope.ColorMap);
            if (color.HasValue) return PowerPointSlideBackground.SolidColor(color.Value);

            OfficeXmlNode gradient = fill.Is(drawing, "gradFill") ? fill : fill.Child(drawing, "gradFill");
            return gradient.Exists
                ? GetBackgroundGradient(gradient, scope, reference)
                : PowerPointSlideBackground.Unsupported("The slide background references a theme background fill type that is not currently supported by OfficeIMO exporters.");
        }

        private static OfficeXmlNode ResolveThemeBackgroundFill(OfficeXmlNode formatScheme, uint? index) {
            if (!index.HasValue || index.Value == 0U || index.Value == 1000U) return default;
            bool background = index.Value >= 1001U;
            uint remaining = index.Value - (background ? 1001U : 1U);
            foreach (OfficeXmlNode fill in formatScheme.Child(OfficeXmlNamespaces.DrawingML,
                background ? "bgFillStyleLst" : "fillStyleLst").Children()) {
                if (remaining-- == 0U) return fill;
            }

            return default;
        }

        // Exports show the picture with its color changes. The public snapshot holds the stored picture.
        private PowerPointSlideBackground GetBackgroundImage(
            OfficeXmlNode blipFill, PowerPointPartRef owner, Func<PowerPointPartRef, byte[]> readImage, Func<byte[], OfficePictureColorEffects, byte[]?>? recolor) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            string? relationshipId = blipFill.Child(drawing, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");
            if (string.IsNullOrWhiteSpace(relationshipId)) {
                return PowerPointSlideBackground.Unsupported("The slide background image is missing its relationship id.");
            }

            if (!owner.TryGetRelationship(relationshipId!, out PowerPointRelationship relationship) || relationship.TargetPart.IsNone) {
                return PowerPointSlideBackground.Unsupported("The slide background image relationship could not be resolved.");
            }

            PowerPointPartRef image = relationship.TargetPart;
            string? contentType = image.ContentType;
            if (OfficeXmlNamespaces.NormalizeRelationshipType(relationship.Type)
                != "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" || contentType == null) {
                return PowerPointSlideBackground.Unsupported("The slide background relationship does not point to an image part.");
            }

            byte[] imageBytes = readImage(image);
            byte[] storedBytes = imageBytes;
            bool keepsStoredColors = false;
            if (recolor != null) {
                var left = new List<string>();
                OfficePictureColorEffects effects = PowerPointSlideImageRenderer.ReadPictureColors(blipFill.Child(drawing, "blip"), this, left);
                byte[]? recolored = effects.IsEmpty ? null : recolor(imageBytes, effects);
                if (recolored != null) {
                    imageBytes = recolored;
                    if (OfficeImageReader.TryIdentifyByContent(recolored, null, out OfficeImageInfo drawn)) contentType = drawn.ContentType;
                }
                keepsStoredColors = left.Count > 0 || !effects.IsEmpty && recolored == null;
            }
            OfficeXmlNode crop = blipFill.Child(drawing, "srcRect");
            OfficeXmlNode tile = blipFill.Child(drawing, "tile");
            if (tile.Exists) {
                const string reason = "The slide background image uses tiled placement, which is not currently supported by OfficeIMO exporters.";
                if (tile.Attribute("flip") is not (null or "none") || crop.Exists && crop.Attributes().Any() ||
                    !OfficeImageReader.TryIdentifyByContent(storedBytes, null, out OfficeImageInfo info)) return PowerPointSlideBackground.Unsupported(reason);
                // A resolution declared on the fill replaces that of the picture.
                double dpi = blipFill.Int32Attribute("dpi") ?? 0;
                return PowerPointSlideBackground.Tiled(new PowerPointBackgroundTiles(imageBytes, contentType,
                    info.Width * 72D / (dpi > 0D ? dpi : info.DpiX) * (tile.Int32Attribute("sx") ?? 100000) / 100000D, info.Height * 72D / (dpi > 0D ? dpi : info.DpiY) * (tile.Int32Attribute("sy") ?? 100000) / 100000D,
                    tile.Attribute("algn"), PowerPointUnits.ToPoints(tile.Int64Attribute("tx") ?? 0L), PowerPointUnits.ToPoints(tile.Int64Attribute("ty") ?? 0L)), reason, keepsStoredColors);
            }

            return PowerPointSlideBackground.Image(imageBytes, contentType, OfficeImageSourceCrop.FromClampedFractions(
                ToCropFraction(crop.Int32Attribute("l")), ToCropFraction(crop.Int32Attribute("t")),
                ToCropFraction(crop.Int32Attribute("r")), ToCropFraction(crop.Int32Attribute("b"))), keepsStoredColors);
        }

        private static double ToCropFraction(int? value) =>
            Math.Min(0.999999D, Math.Max(0D, (value ?? 0) / 100000D));

        private static PowerPointSlideBackground GetBackgroundGradient(
            OfficeXmlNode gradient, PowerPointThemeScope scope, OfficeXmlNode placeholderColor = default) {
            const int drawing = OfficeXmlNamespaces.DrawingML;
            OfficeXmlNode linear = gradient.Child(drawing, "lin");
            if (linear.IsNone) {
                return PowerPointSlideBackground.Unsupported("The slide background uses a path or radial gradient, which is not currently supported by OfficeIMO exporters.");
            }

            OfficeXmlNode first = default, last = default;
            int firstPosition = int.MaxValue, lastPosition = int.MinValue;
            foreach (OfficeXmlNode stop in gradient.Child(drawing, "gsLst").Children(drawing, "gs")) {
                int position = stop.Int32Attribute("pos") ?? 0;
                if (first.IsNone || position < firstPosition) {
                    first = stop;
                    firstPosition = position;
                }
                if (last.IsNone || position >= lastPosition) {
                    last = stop;
                    lastPosition = position;
                }
            }

            if (first == last) {
                return PowerPointSlideBackground.Unsupported("The slide background gradient has fewer than two stops.");
            }

            OfficeColor? startColor = OfficeOpenXmlThemeColorResolver.ResolveColor(first, scope.ColorScheme, placeholderColor, scope.ColorMap);
            OfficeColor? endColor = OfficeOpenXmlThemeColorResolver.ResolveColor(last, scope.ColorScheme, placeholderColor, scope.ColorMap);
            if (!startColor.HasValue || !endColor.HasValue ||
                !PowerPointSlideImageRenderer.TryResolveGradientStops(gradient, scope.ColorScheme, placeholderColor, scope.ColorMap, out IReadOnlyList<OfficeGradientStop>? stops)) {
                return PowerPointSlideBackground.Unsupported("The slide background gradient uses colors that could not be resolved.");
            }

            double angle = (linear.Int32Attribute("ang") ?? 0) / 60000D;
            return PowerPointSlideBackground.LinearGradient(startColor.Value, endColor.Value, angle, stops!, linear.BooleanAttribute("scaled") == true);
        }


    }
}
