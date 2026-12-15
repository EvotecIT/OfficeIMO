using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Represents an image placed on a slide.
    /// </summary>
    public sealed partial class PowerPointImage : PowerPointShape {
        internal PowerPointImage(PowerPointSlide slide, OfficeXmlTree tree, int node) : base(slide, tree, node) {
        }

        internal PowerPointImage(OpenXml.PowerPointPartRef part, OfficeXmlTree tree, int node) : base(part, tree, node) {
        }

        internal PowerPointImage(PowerPointPartRef part, OfficeXmlNode element) : base(part, element) {
        }

        /// <summary>
        ///     Gets the MIME content type of the underlying image.
        /// </summary>
        public string? ContentType => GetImagePartRef().ContentType;

        internal Uri? ClickHyperlink {
            get {
                const int presentation = OfficeXmlNamespaces.PresentationML;
                OfficeXmlNode hyperlink = XmlElement.Child(presentation, "nvPicPr").Child(presentation, "cNvPr")
                    .Child(Drawing, "hlinkClick");
                return PowerPointHyperlinkResolver.Resolve(OwnerPartRef, SlidePartRef, hyperlink);
            }
        }

        /// <summary>
        ///     Replaces the picture's image with one read from a stream. The format is detected from the content;
        ///     the picture keeps its position, size, crop and effects.
        /// </summary>
        /// <param name="image">Stream containing the new image.</param>
        /// <returns>This picture.</returns>
#pragma warning disable RS0026 // Each overload takes a different image input.
        public PowerPointImage ReplaceImage(Stream image) => ReplaceImage(PowerPointImageInput.ReadAll(image, nameof(image)));

        /// <summary>
        ///     Replaces the picture's image with the given bytes. The format is detected from the content;
        ///     the picture keeps its position, size, crop and effects.
        /// </summary>
        /// <param name="image">The new image bytes.</param>
        /// <returns>This picture.</returns>
        public PowerPointImage ReplaceImage(byte[] image) {
            OfficeIMO.OfficeImageFormat format = PowerPointImageInput.Detect(image, nameof(image));
            using var stream = new MemoryStream(image, writable: false);
            ReplaceImageCore(stream, format);
            return this;
        }

        /// <summary>
        ///     Replaces the picture's image with a file; the picture keeps its position, size, crop and effects.
        /// </summary>
        /// <param name="imagePath">Path to the new image file.</param>
        /// <returns>This picture.</returns>
        public PowerPointImage ReplaceImage(string imagePath) {
            ArgumentNullException.ThrowIfNull(imagePath);
            if (!File.Exists(imagePath)) {
                throw new FileNotFoundException("Image file not found.", imagePath);
            }

            OfficeIMO.OfficeImageFormat type = GetImagePartType(imagePath);
            using FileStream stream = new(imagePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            ReplaceImageCore(stream, type);
            return this;
        }
#pragma warning restore RS0026

        internal void ReplaceImageCore(Stream newImage, OfficeIMO.OfficeImageFormat type) {
            ArgumentNullException.ThrowIfNull(newImage);

            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(newImage, type);
            if (normalized != null) {
                ReplaceImageCore(normalized, OfficeIMO.OfficeImageFormat.Png);
                return;
            }

            PowerPointPartRef part = OwnerPartRef;
            if (part.Kind != PowerPointPartKind.Slide) {
                throw new InvalidOperationException("This picture is not owned by a slide part.");
            }
            if (ImageBlip.IsNone) throw new InvalidOperationException("Picture has no image");

            string id = PowerPointSlide.AddImagePayload(part, newImage, type, PowerPointImageContentTypes.GetExtension(type), rootedTarget: true);
            OfficeXmlNode blip = ImageBlip;
            var replaced = new HashSet<string>(StringComparer.Ordinal);
            if (blip.Attribute(OfficeXmlNamespaces.Relationships, "embed") is { Length: > 0 } previous) replaced.Add(previous);
            blip.SetAttribute(OfficeXmlNamespaces.Relationships, "embed", id);
            RemoveVectorSources(blip, replaced);
            part.MarkEdited();
            foreach (string oldId in replaced) part.RemoveRelationshipIfUnused(oldId, part);
        }

        private static void RemoveVectorSources(OfficeXmlNode blip, ISet<string> replaced) {
            OfficeXmlNode extensions = blip.Child(Drawing, "extLst");
            if (extensions.IsNone) return;
            foreach (OfficeXmlNode extension in extensions.Children(Drawing, "ext").ToList()) {
                OfficeXmlNode vector = extension.Child(SvgBlipNamespace, "svgBlip");
                if (vector.IsNone) continue;
                if (vector.Attribute(OfficeXmlNamespaces.Relationships, "embed") is { Length: > 0 } id) replaced.Add(id);
                RemovePictureChild(extension);
            }
            bool empty = extensions.Tree is { } tree
                ? extensions.FirstChild.IsNone && !tree.HasTrailingMarkup(extensions.Node)
                : extensions.ChildNodes().Count == 0;
            if (empty) {
                RemovePictureChild(extensions);
            }
        }

        private static void RemovePictureChild(OfficeXmlNode child) {
            if (child.Tree is { } tree) tree.RemoveKeepingAdjacentMarkup(child.Node);
            else child.Remove();
        }

        /// <summary>
        ///     Gets or sets the source crop as fractions (0..1) trimmed from each edge of the image.
        ///     <see cref="OfficeImageSourceCrop.None" /> removes the crop.
        /// </summary>
        public OfficeImageSourceCrop Crop {
            get => GetCrop();
            set => CropPercent(value.Left * 100D, value.Top * 100D, value.Right * 100D, value.Bottom * 100D);
        }

        internal PowerPointImage CropPercent(double leftPercent, double topPercent, double rightPercent, double bottomPercent) {
            ValidatePercent(leftPercent, nameof(leftPercent));
            ValidatePercent(topPercent, nameof(topPercent));
            ValidatePercent(rightPercent, nameof(rightPercent));
            ValidatePercent(bottomPercent, nameof(bottomPercent));

            if (IsZero(leftPercent) && IsZero(topPercent) && IsZero(rightPercent) && IsZero(bottomPercent)) {
                ResetCrop();
                return this;
            }

            int left = ToCropValue(leftPercent);
            int top = ToCropValue(topPercent);
            int right = ToCropValue(rightPercent);
            int bottom = ToCropValue(bottomPercent);
            SetSourceRectangle(left, top, right, bottom);
            return this;
        }

        internal void ResetCrop() {
            SetSourceRectangle(null, null, null, null);
        }

        internal OfficeImageSourceCrop GetCrop() {
            OfficeXmlNode crop = PictureBlipFill.Child(OfficeXmlNamespaces.DrawingML, "srcRect");
            if (crop.IsNone) return OfficeImageSourceCrop.None;
            return OfficeImageSourceCrop.FromClampedFractions(
                ToCropFraction(crop.Int32Attribute("l")), ToCropFraction(crop.Int32Attribute("t")),
                ToCropFraction(crop.Int32Attribute("r")), ToCropFraction(crop.Int32Attribute("b")));
        }

        // Fits a picture of the given pixel size into the current shape bounds, cropping to fill or shrinking to fit.
        internal void FitToBox(double imageWidth, double imageHeight, bool crop) {
            if (imageWidth <= 0) {
                throw new ArgumentOutOfRangeException(nameof(imageWidth));
            }
            if (imageHeight <= 0) {
                throw new ArgumentOutOfRangeException(nameof(imageHeight));
            }

            double boxWidth = Width.ToEmus();
            double boxHeight = Height.ToEmus();
            if (boxWidth <= 0 || boxHeight <= 0) {
                throw new InvalidOperationException("Picture has invalid dimensions.");
            }

            double imageAspect = imageWidth / imageHeight;
            double boxAspect = boxWidth / boxHeight;

            if (crop) {
                double left = 0;
                double top = 0;
                double right = 0;
                double bottom = 0;

                if (imageAspect > boxAspect) {
                    double cropRatio = 1 - (boxAspect / imageAspect);
                    left = cropRatio / 2;
                    right = cropRatio / 2;
                } else if (imageAspect < boxAspect) {
                    double cropRatio = 1 - (imageAspect / boxAspect);
                    top = cropRatio / 2;
                    bottom = cropRatio / 2;
                }

                CropPercent(left * 100, top * 100, right * 100, bottom * 100);
            } else {
                ResetCrop();

                double newWidth;
                double newHeight;

                if (imageAspect > boxAspect) {
                    newWidth = boxWidth;
                    newHeight = boxWidth / imageAspect;
                } else {
                    newHeight = boxHeight;
                    newWidth = boxHeight * imageAspect;
                }

                long deltaX = (long)Math.Round((boxWidth - newWidth) / 2);
                long deltaY = (long)Math.Round((boxHeight - newHeight) / 2);

                Left += OfficeIMO.OfficeLength.Emus(deltaX);
                Top += OfficeIMO.OfficeLength.Emus(deltaY);
                Width = OfficeIMO.OfficeLength.Emus((long)Math.Round(newWidth));
                Height = OfficeIMO.OfficeLength.Emus((long)Math.Round(newHeight));
            }
        }

        private static OfficeIMO.OfficeImageFormat GetImagePartType(string imagePath) {
            return PowerPointImageFormatExtensions.FromImagePath(imagePath);
        }

        private static void ValidatePercent(double value, string paramName) {
            if (value < 0 || value > 100) {
                throw new ArgumentOutOfRangeException(paramName, "Percent must be between 0 and 100.");
            }
        }

        private static int ToCropValue(double percent) {
            return (int)Math.Round(percent * 1000);
        }

        private static double ToCropFraction(int? value) {
            if (!value.HasValue) {
                return 0D;
            }

            return Math.Min(0.999999D, Math.Max(0D, value.Value / 100000D));
        }

        private static bool IsZero(double value) {
            return Math.Abs(value) < 0.000001d;
        }

        private void SetSourceRectangle(int? left, int? top, int? right, int? bottom) {
            OfficeXmlNode fill = PictureBlipFill;
            OfficeXmlNode rect = fill.Child(Drawing, "srcRect");
            if (left == null && top == null && right == null && bottom == null) {
                if (rect.IsNone) return;
                RemovePictureChild(rect);
                OwnerPartRef.MarkEdited();
                return;
            }

            if (fill.IsNone) {
                const int presentation = OfficeXmlNamespaces.PresentationML;
                OfficeXmlNode picture = XmlElement;
                fill = picture.InsertBefore(picture.CreateElement(presentation, "blipFill"),
                    picture.Child(presentation, "spPr"));
            }
            bool add = rect.IsNone;
            if (add) rect = fill.CreateElement(Drawing, "srcRect");
            rect.SetInt32Attribute("l", left);
            rect.SetInt32Attribute("t", top);
            rect.SetInt32Attribute("r", right);
            rect.SetInt32Attribute("b", bottom);
            if (add) {
                OfficeXmlNode blip = fill.Child(Drawing, "blip");
                fill.InsertBefore(rect, blip.Exists ? blip.NextSibling : fill.FirstChild);
            }
            OwnerPartRef.MarkEdited();
        }

    }
}
