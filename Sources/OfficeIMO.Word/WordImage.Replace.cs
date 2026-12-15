using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordImage {
        /// <summary>
        /// Replaces the picture's image with the one in <paramref name="imageStream"/>, keeping the picture's size,
        /// position, wrapping, crop, effects and alt text. An externally linked picture becomes an embedded one.
        /// The format is read from the content. The caller's stream is not disposed.
        /// </summary>
        /// <param name="imageStream">The new image.</param>
        /// <returns>This image.</returns>
        public WordImage ReplaceImage(Stream imageStream) {
            ArgumentNullException.ThrowIfNull(imageStream);
            ReplaceImageCore(imageStream, WordParagraph.ResolveImageFileName(imageStream, null));
            return this;
        }

        /// <summary>Replaces the picture's image with <paramref name="imageBytes"/>; see <see cref="ReplaceImage(Stream)"/>.</summary>
        /// <param name="imageBytes">The new image.</param>
        /// <returns>This image.</returns>
        public WordImage ReplaceImage(byte[] imageBytes) {
            ArgumentNullException.ThrowIfNull(imageBytes);
            using var stream = new MemoryStream(imageBytes, writable: false);
            return ReplaceImage(stream);
        }

        private void ReplaceImageCore(Stream imageStream, string fileName) {
            ArgumentNullException.ThrowIfNull(imageStream);
            ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
            OfficeXmlNode occurrence = OccurrenceNode;
            if (occurrence.Parent.IsNone) throw new InvalidOperationException("The image occurrence is no longer attached to the document.");
            WordPartView owner = GetContainingPart() ?? throw new InvalidOperationException("The image isn't in a part of the document.");
            OfficeXmlNode vml = VmlImageData;
            OfficeXmlNode blip = ImageBlipNode;
            if (vml.IsNone && blip.IsNone) throw new InvalidOperationException("The picture has no image to replace.");

            string? previous = _externalRelationshipId ?? RelationshipId;
            string[] previousSvg = GetSvgRelationshipIds(includeInactiveBranches: true).Distinct(StringComparer.Ordinal).ToArray();

            (string relationshipId, string? svgRelationshipId) = Helpers.UseSeekableImageStream(imageStream, stream => {
                if (OfficeImageReader.FromExtension(fileName) != OfficeImageFormat.Svg || vml.Exists) {
                    string id = WithEmbeddableImage(stream, fileName, (content, _, characteristics) => {
                        content.Position = 0;
                        return owner.AddImagePart(OfficeImageInfo.GetContentType(characteristics.Type), content);
                    });
                    return (id, (string?)null);
                }
                // An SVG picture shows a PNG rendering to readers without SVG support, as pictures added as SVG do.
                if (!TryCreateSvgPngFallback(stream, out byte[] svg, out byte[] png, out _, out _)) {
                    string only = owner.AddImagePart("image/svg+xml", new MemoryStream(svg, writable: false));
                    return (only, only);
                }
                string fallback = owner.AddImagePart("image/png", new MemoryStream(png, writable: false));
                return (fallback, owner.AddImagePart("image/svg+xml", new MemoryStream(svg, writable: false)));
            });

            if (vml.Exists) {
                vml.SetAttribute(WordXml.R, "id", relationshipId);
            } else {
                blip.RemoveAttribute(WordXml.R, "link");
                blip.SetAttribute(WordXml.R, "embed", relationshipId);
                OfficeXmlNode extensions = blip.Child(WordXml.A, "extLst");
                foreach (OfficeXmlNode extension in extensions.Elements(WordXml.A, "ext").ToList()) {
                    if (string.Equals(extension.Attribute("uri"), OfficeIMO.Core.Internal.OfficeSvgPictureFallback.BlipExtensionUri, StringComparison.OrdinalIgnoreCase)) {
                        extension.Remove();
                    }
                }
                if (svgRelationshipId != null) {
                    if (extensions.IsNone) extensions = blip.Append(blip.CreateElement(WordXml.A, "extLst"));
                    OfficeXmlNode extension = extensions.Append(extensions.CreateElement(WordXml.A, "ext"));
                    extension.SetAttribute("uri", OfficeIMO.Core.Internal.OfficeSvgPictureFallback.BlipExtensionUri);
                    OfficeXmlNode svg = extension.Append(extension.CreateElement(SvgNamespace, "svgBlip", "asvg"));
                    svg.SetAttribute(WordXml.R, "embed", svgRelationshipId);
                }
            }
            _externalRelationshipId = null;
            MarkImageChanged();

            // The old image goes with its relationship unless another picture in the part still shows it.
            string relationshipNamespace = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.KnownUri(WordXml.R)!;
            foreach (string id in previousSvg.Concat(previous == null ? Array.Empty<string>() : new[] { previous }).Distinct(StringComparer.Ordinal)) {
                if (id == relationshipId || id == svgRelationshipId) continue;
                if (owner.Root.DescendantElements().Any(node => node.Attributes().Any(
                    attribute => attribute.NamespaceUri == relationshipNamespace && attribute.Value == id))) continue;
                owner.RemoveImageRelationship(id);
            }
        }

        /// <summary>Replaces the picture's image with the image file at <paramref name="filePath"/>; see <see cref="ReplaceImage(Stream)"/>.</summary>
        /// <param name="filePath">Path of the new image; its extension identifies SVG images.</param>
        /// <returns>This image.</returns>
        public WordImage ReplaceImage(string filePath) {
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            using FileStream stream = File.OpenRead(filePath);
            ReplaceImageCore(stream, Path.GetFileName(filePath));
            return this;
        }
    }
}
