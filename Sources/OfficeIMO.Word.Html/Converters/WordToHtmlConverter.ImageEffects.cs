using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Picture effects this export draws; any other effect on the picture is reported as omitted.
        private static readonly HashSet<string> DrawnImageEffects = new HashSet<string>(StringComparer.Ordinal) {
            "alphaModFix", "alphaRepl", "grayscl", "lum", "blur", "biLevel", "duotone", "extLst",
        };

        /// <summary>
        /// Draws a picture's crop, rotation, flips, transparency and color effects with CSS, as Word shows them, and
        /// returns the element that stands for the picture in the text: the picture itself, or a clipping frame that
        /// holds it when it is cropped. A duotone recolor needs an SVG filter, which is added to <paramref name="target"/>.
        /// </summary>
        private static IElement ApplyImageEffects(IDocument owner, IElement image, WordImage source, WordHtmlExportOptions options,
            ref int filterCount, List<INode> target) {
            OfficeXmlNode blip = source.ImageBlipNode;
            IElement outer = image;
            if (CreateCropFrame(owner, image, source) is { } frame) outer = frame;

            var styles = new List<string>();
            var transforms = new List<string>();
            if (source.Rotation is double rotation && rotation % 360D != 0D) transforms.Add("rotate(" + rotation.ToString(CultureInfo.InvariantCulture) + "deg)");
            if (source.HorizontalFlip == true) transforms.Add("scaleX(-1)");
            if (source.VerticalFlip == true) transforms.Add("scaleY(-1)");
            if (transforms.Count > 0) styles.Add("transform:" + string.Join(" ", transforms));

            if (blip.IsNone) {
                AppendStyles(owner, outer, styles);
                return outer;
            }

            // Fixed opacity replaces the picture's own alpha; CSS opacity scales it, so the two differ only where the
            // picture is already partly transparent.
            bool fixedOpacity = !blip.Child(WordXml.A, "alphaRepl").IsNone && source.FixedOpacity is int;
            double? opacity = fixedOpacity ? source.FixedOpacity!.Value / 100D
                : source.Transparency is int transparency ? (100 - transparency) / 100D : null;
            if (opacity is double alpha && alpha < 1D) styles.Add("opacity:" + FormatImageEffectNumber(Math.Max(alpha, 0D)));

            var filters = new List<string>();
            bool approximated = fixedOpacity;
            if (source.GrayScale == true) filters.Add("grayscale(1)");
            if (!blip.Child(WordXml.A, "biLevel").IsNone) {
                // Black and white: a gray picture pushed to full contrast around its threshold.
                double threshold = (source.BlackWhiteThreshold ?? 50) / 100D;
                filters.Add("grayscale(1)");
                filters.Add("brightness(" + FormatImageEffectNumber(0.5D / Math.Max(threshold, 0.01D)) + ")");
                filters.Add("contrast(100)");
                approximated = true;
            }
            int brightness = source.LuminanceBrightness ?? 0, contrast = source.LuminanceContrast ?? 0;
            if (brightness != 0) filters.Add("brightness(" + FormatImageEffectNumber(Math.Max(1D + brightness / 100D, 0D)) + ")");
            if (contrast != 0) filters.Add("contrast(" + FormatImageEffectNumber(Math.Max(1D + contrast / 100D, 0D)) + ")");
            if (brightness != 0 || contrast != 0) approximated = true;
            if (source.BlurRadius is { } blur && blur.ToEmus() > 0) {
                // Word's blur radius reaches the full spread; CSS takes a standard deviation, about half of it.
                filters.Add("blur(" + FormatImageEffectNumber(blur.ToEmus() / EmusPerPixel / 2D) + "px)");
                approximated = true;
            }
            if (source.DuotoneColor1 is OfficeColor dark && source.DuotoneColor2 is OfficeColor light) {
                string filterId = "officeimo-image-filter-" + (++filterCount).ToString(CultureInfo.InvariantCulture);
                target.Add(CreateDuotoneFilter(owner, filterId, dark, light));
                filters.Add("url(#" + filterId + ")");
            }
            if (filters.Count > 0) styles.Add("filter:" + string.Join(" ", filters));
            AppendStyles(owner, outer, styles);

            if (approximated) {
                AddExportDiagnostic(options, "word-image-effect-approximation",
                    "A Word picture's fixed opacity, brightness, contrast, blur or black-and-white effect is drawn with the nearest CSS equivalent.",
                    OfficeConversionLossKind.Approximation);
            }
            if (blip.Elements().Any(_ => _.NamespaceId == WordXml.A && !DrawnImageEffects.Contains(_.LocalName)) ||
                !blip.Child(WordXml.A, "duotone").IsNone && !filters.Any(_ => _.StartsWith("url(", StringComparison.Ordinal))) {
                AddExportDiagnostic(options, "word-image-effect-omitted",
                    "A Word picture effect such as color change, tint or recolor with theme colors is not drawn in HTML.",
                    OfficeConversionLossKind.Omission);
            }
            return outer;
        }

        /// <summary>
        /// A cropped picture as Word shows it: a frame the size of the picture on the page that clips the whole image,
        /// scaled and shifted so the frame shows the crop window. Null when the picture is not cropped.
        /// </summary>
        private static IElement? CreateCropFrame(IDocument owner, IElement image, WordImage source) {
            double left = source.CropLeftRatio ?? 0D, top = source.CropTopRatio ?? 0D;
            double right = source.CropRightRatio ?? 0D, bottom = source.CropBottomRatio ?? 0D;
            if (left == 0D && top == 0D && right == 0D && bottom == 0D) return null;
            if (source.Width is not { } frameWidth || source.Height is not { } frameHeight) return null;
            double visibleWidth = 1D - left - right, visibleHeight = 1D - top - bottom;
            if (visibleWidth <= 0D || visibleHeight <= 0D) return null;

            double width = frameWidth.ToPixels(), height = frameHeight.ToPixels();
            double fullWidth = width / visibleWidth, fullHeight = height / visibleHeight;
            IElement frame = CreateOutputElement(owner, "span");
            SetOutputAttribute(owner, frame, "class", "officeimo-image-crop", "Image:crop");
            SetOutputAttribute(owner, frame, "style",
                "display:inline-block;overflow:hidden;vertical-align:bottom;width:" + FormatImageEffectNumber(width) + "px;height:" + FormatImageEffectNumber(height) + "px",
                "Image:crop");
            // An inline SVG can carry its own paint styles (fill, stroke, color) on its root; keep them and replace only geometry.
            string geometry = "display:block;max-width:none;width:" + FormatImageEffectNumber(fullWidth) + "px;height:" + FormatImageEffectNumber(fullHeight) +
                "px;margin:" + FormatImageEffectNumber(-top * fullHeight) + "px 0 0 " + FormatImageEffectNumber(-left * fullWidth) + "px";
            string[] ownDeclarations = (image.GetAttribute("style") ?? string.Empty)
                .Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(_ => _.Trim())
                .Where(_ => _.Length > 0 && !IsCropGeometryDeclaration(_))
                .ToArray();
            SetOutputAttribute(owner, image, "style",
                ownDeclarations.Length == 0 ? geometry : string.Join(";", ownDeclarations) + ";" + geometry, "Image:crop");
            frame.AppendChild(image);
            return frame;
        }

        /// <summary>
        /// Word's duotone recolor as an SVG filter: the picture's gray level picks a color between the dark and the
        /// light duotone color.
        /// </summary>
        private static IElement CreateDuotoneFilter(IDocument owner, string filterId, OfficeColor dark, OfficeColor light) {
            IElement svg = CreateOutputSvgElement(owner, "svg");
            SetOutputAttribute(owner, svg, "width", "0", "Image:duotone");
            SetOutputAttribute(owner, svg, "height", "0", "Image:duotone");
            SetOutputAttribute(owner, svg, "aria-hidden", "true", "Image:duotone");
            SetOutputAttribute(owner, svg, "style", "position:absolute", "Image:duotone");
            IElement filter = Append(svg, "filter");
            SetOutputAttribute(owner, filter, "id", filterId, "Image:duotone");
            SetOutputAttribute(owner, filter, "color-interpolation-filters", "sRGB", "Image:duotone");
            IElement gray = Append(filter, "feColorMatrix");
            SetOutputAttribute(owner, gray, "type", "saturate", "Image:duotone");
            SetOutputAttribute(owner, gray, "values", "0", "Image:duotone");
            IElement transfer = Append(filter, "feComponentTransfer");
            AddChannel("feFuncR", dark.R, light.R);
            AddChannel("feFuncG", dark.G, light.G);
            AddChannel("feFuncB", dark.B, light.B);
            return svg;

            IElement Append(IElement parent, string tagName) =>
                parent.AppendChild(CreateOutputSvgElement(owner, tagName)) as IElement ?? throw new InvalidOperationException();

            void AddChannel(string tagName, byte from, byte to) {
                IElement channel = Append(transfer, tagName);
                SetOutputAttribute(owner, channel, "type", "table", "Image:duotone");
                SetOutputAttribute(owner, channel, "tableValues", FormatImageEffectNumber(from / 255D) + " " + FormatImageEffectNumber(to / 255D), "Image:duotone");
            }
        }

        private static bool IsCropGeometryDeclaration(string declaration) {
            int colon = declaration.IndexOf(':');
            string property = (colon < 0 ? declaration : declaration.Substring(0, colon)).Trim().ToLowerInvariant();
            // Size limits are geometry too: a kept max-height would hold the picture smaller than its crop frame.
            return property is "display" or "width" or "height" or "min-width" or "min-height" or "max-width" or "max-height" or "margin" ||
                property.StartsWith("margin-", StringComparison.Ordinal);
        }

        private static void AppendStyles(IDocument owner, IElement element, List<string> styles) {
            if (styles.Count == 0) return;
            string? ownStyle = element.GetAttribute("style");
            string added = string.Join(";", styles);
            SetOutputAttribute(owner, element, "style",
                string.IsNullOrWhiteSpace(ownStyle) ? added : ownStyle!.TrimEnd(' ', ';') + ";" + added, "Image:effects");
        }

        // Adding zero turns -0 into 0, so an uncropped edge writes "0px" rather than "-0px".
        private static string FormatImageEffectNumber(double value) => (value + 0D).ToString("0.##", CultureInfo.InvariantCulture);
    }
}
