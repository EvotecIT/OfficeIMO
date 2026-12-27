using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        private const int BackgroundPml = OfficeXmlNamespaces.PresentationML;
        private const int BackgroundDrawing = OfficeXmlNamespaces.DrawingML;

        /// <summary>
        ///     Gets or sets the local solid background color, retaining native theme slots and opacity.
        /// </summary>
        public OfficeColor? BackgroundColor {
            get => PowerPointDrawingColor.Read(BackgroundOf(PartRef).Child(BackgroundPml, "bgPr").Child(BackgroundDrawing, "solidFill"));
            set {
                if (value is not { } color) {
                    PowerPointPartRef current = PartRef;
                    RemoveBackgroundFill(current, EnsureCommonSlideData(current), "solidFill");
                    return;
                }

                OfficeTheme? theme = PowerPointDrawingColor.NeedsTheme(color) ? AuthoringTheme : null;
                ClearBackgroundImage();
                PowerPointPartRef part = PartRef;
                OfficeXmlNode data = EnsureCommonSlideData(part);
                SetBackgroundFill(part, data, PowerPointDrawingColor.CreateFill(data, color, theme));
            }
        }

        /// <summary>Sets an explicit no-fill slide background, overriding inherited theme fills.</summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBackgroundNoFill() {
            PowerPointPartRef part = PartRef;
            OfficeXmlNode data = EnsureCommonSlideData(part);
            OfficeXmlNode background = data.CreateElement(BackgroundPml, "bg");
            background.Append(background.CreateElement(BackgroundPml, "bgPr"))
                .Append(background.CreateElement(BackgroundDrawing, "noFill"));
            data.RemoveChildren(BackgroundPml, "bg");
            data.InsertOrdered(background, PCommonSlideDataView.Order);
            part.MarkEdited();
        }

        /// <summary>
        ///     Sets a background image for the slide.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBackgroundImage(string imagePath) {
            ArgumentNullException.ThrowIfNull(imagePath);
            if (!File.Exists(imagePath)) {
                throw new FileNotFoundException("Image file not found.", imagePath);
            }

            OfficeIMO.OfficeImageFormat imageType = GetImagePartType(imagePath);
            using FileStream stream = new(imagePath, FileMode.Open, FileAccess.Read);
            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(stream, imageType);
            if (normalized != null) {
                SetBackgroundImageFromStream(normalized, OfficeIMO.OfficeImageFormat.Png);
                return;
            }
            string imageExtension = PowerPointImageContentTypes.GetExtension(imageType, imagePath);
            SetBackgroundImageCore(stream, imageType, imageExtension);
        }

        /// <summary>
        /// Sets a background image for the slide from a readable image stream. The format is detected from the content.
        /// </summary>
        /// <param name="image">Stream containing the image data.</param>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBackgroundImage(Stream image) {
            byte[] bytes = PowerPointImageInput.ReadAll(image, nameof(image));
            using var stream = new MemoryStream(bytes, writable: false);
            SetBackgroundImageFromStream(stream, PowerPointImageInput.Detect(bytes, nameof(image)));
        }

        internal void SetBackgroundImageFromStream(Stream image, OfficeIMO.OfficeImageFormat imageType) {
            ArgumentNullException.ThrowIfNull(image);
            if (!image.CanRead) {
                throw new ArgumentException("Image stream must be readable.", nameof(image));
            }

            using MemoryStream? normalized = PowerPointImageNormalization.NormalizeHeicForEmbedding(image, imageType);
            if (normalized != null) {
                SetBackgroundImageFromStream(normalized, OfficeIMO.OfficeImageFormat.Png);
                return;
            }
            SetBackgroundImageCore(image, imageType, PowerPointImageContentTypes.GetExtension(imageType));
        }

        internal static string AddImagePayload(PowerPointPartRef part, Stream image, OfficeImageFormat format, string extension, bool rootedTarget = false) {
            if (part.Document is not { CanEditPackage: true } document) throw new InvalidOperationException("The slide part cannot be edited.");

            if (image.CanSeek) image.Position = 0;
            using var buffer = new MemoryStream();
            image.CopyTo(buffer);
            if (!document.TryAddPackageImagePart(part.Name, buffer.ToArray(), PowerPointImageContentTypes.For(format),
                    extension, out string id, out _, out _, reuse: false, rootedTarget: rootedTarget)) {
                throw new InvalidOperationException("The slide image part could not be added.");
            }
            return id;
        }

        /// <summary>Repeats the background picture over the slide in tiles of the given size instead of stretching it.</summary>
        internal void TileBackgroundImage(OfficeImageInfo image, double width, double height, string alignment, double offsetX, double offsetY) {
            PowerPointPartRef part = PartRef;
            OfficeXmlNode fill = part.Root.Child(BackgroundPml, "cSld").Child(BackgroundPml, "bg").Child(BackgroundPml, "bgPr").Child(BackgroundDrawing, "blipFill");
            if (fill.IsNone) return;
            fill.RemoveChildren(BackgroundDrawing, "stretch");
            OfficeXmlNode tile = fill.Append(fill.CreateElement(BackgroundDrawing, "tile"));
            tile.SetInt64Attribute("tx", PowerPointUnits.FromPoints(offsetX));
            tile.SetInt64Attribute("ty", PowerPointUnits.FromPoints(offsetY));
            tile.SetInt32Attribute("sx", Scale(width, image.Width * 72D / image.DpiX));
            tile.SetInt32Attribute("sy", Scale(height, image.Height * 72D / image.DpiY));
            tile.SetAttribute("flip", "none");
            tile.SetAttribute("algn", alignment);
            part.MarkEdited();

            static int Scale(double wanted, double natural) => (int)Math.Round(Math.Min(20000D, Math.Max(0.001D, wanted / natural)) * 100000D);
        }

        private void SetBackgroundImageCore(Stream image, OfficeImageFormat imageType, string imageExtension) {
            PowerPointPartRef part = PartRef;
            string relationshipId = AddImagePayload(part, image, imageType, imageExtension);
            OfficeXmlNode data = EnsureCommonSlideData(part);
            string? previousRelationshipId = BackgroundImageRelationship(data);
            OfficeXmlNode fill = data.CreateElement(BackgroundDrawing, "blipFill");
            fill.Append(fill.CreateElement(BackgroundDrawing, "blip"))
                .SetAttribute(OfficeXmlNamespaces.Relationships, "embed", relationshipId);
            fill.Append(fill.CreateElement(BackgroundDrawing, "stretch")).Append(fill.CreateElement(BackgroundDrawing, "fillRect"));
            SetBackgroundFill(part, data, fill);
            if (previousRelationshipId != null) part.RemoveRelationshipIfUnused(previousRelationshipId, default);
        }

        /// <summary>
        ///     Sets a linear gradient background, retaining theme roles and color opacity.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetBackgroundGradient(OfficeColor startColor, OfficeColor endColor, double angleDegrees = 135d) {
            int angle = ToOpenXmlAngle(angleDegrees);
            OfficeTheme? theme = PowerPointDrawingColor.NeedsTheme(startColor) || PowerPointDrawingColor.NeedsTheme(endColor)
                ? AuthoringTheme : null;
            ClearBackgroundImage();
            PowerPointPartRef part = PartRef;
            OfficeXmlNode data = EnsureCommonSlideData(part);
            OfficeXmlNode gradient = data.CreateElement(BackgroundDrawing, "gradFill");
            gradient.SetBooleanAttribute("rotWithShape", true);
            OfficeXmlNode stops = gradient.Append(gradient.CreateElement(BackgroundDrawing, "gsLst"));
            OfficeXmlNode first = stops.Append(stops.CreateElement(BackgroundDrawing, "gs"));
            first.SetInt32Attribute("pos", 0);
            PowerPointDrawingColor.Append(first, startColor, theme);
            OfficeXmlNode last = stops.Append(stops.CreateElement(BackgroundDrawing, "gs"));
            last.SetInt32Attribute("pos", 100000);
            PowerPointDrawingColor.Append(last, endColor, theme);
            OfficeXmlNode linear = gradient.Append(gradient.CreateElement(BackgroundDrawing, "lin"));
            linear.SetInt32Attribute("ang", angle);
            linear.SetBooleanAttribute("scaled", false);
            SetBackgroundFill(part, data, gradient);
        }

        /// <summary>
        ///     Clears any background image from the slide.
        /// </summary>
        public void ClearBackgroundImage() {
            PowerPointPartRef part = PartRef;
            OfficeXmlNode data = part.Root.Child(BackgroundPml, "cSld");
            string? previousRelationshipId = BackgroundImageRelationship(data);
            RemoveBackgroundFill(part, data, "blipFill");
            if (previousRelationshipId != null) part.RemoveRelationshipIfUnused(previousRelationshipId, default);
        }

        private static string? BackgroundImageRelationship(OfficeXmlNode data) =>
            data.Child(BackgroundPml, "bg").Child(BackgroundPml, "bgPr").Child(BackgroundDrawing, "blipFill")
                .Child(BackgroundDrawing, "blip").Attribute(OfficeXmlNamespaces.Relationships, "embed");

        private static void RemoveBackgroundFill(PowerPointPartRef part, OfficeXmlNode data, string name) {
            OfficeXmlNode background = data.Child(BackgroundPml, "bg");
            OfficeXmlNode properties = background.Child(BackgroundPml, "bgPr");
            if (properties.IsNone) return;
            properties.RemoveChildren(BackgroundDrawing, name);
            if (properties.FirstChild.IsNone) background.Remove();
            part.MarkEdited();
        }

        private static void SetBackgroundFill(PowerPointPartRef part, OfficeXmlNode data, OfficeXmlNode fill) {
            OfficeXmlNode background = data.GetOrAddChild(BackgroundPml, "bg", PCommonSlideDataView.Order);
            OfficeXmlNode properties = background.GetOrPrependChild(BackgroundPml, "bgPr");
            properties.RemoveChildren(BackgroundDrawing, "blipFill");
            properties.RemoveChildren(BackgroundDrawing, "gradFill");
            properties.RemoveChildren(BackgroundDrawing, "grpFill");
            properties.RemoveChildren(BackgroundDrawing, "noFill");
            properties.RemoveChildren(BackgroundDrawing, "pattFill");
            properties.RemoveChildren(BackgroundDrawing, "solidFill");
            properties.Append(fill);
            part.MarkEdited();
        }

        private static int ToOpenXmlAngle(double degrees) {
            double normalized = degrees % 360d;
            if (normalized < 0) normalized += 360d;
            return (int)Math.Round(normalized * 60000d);
        }
    }
}
