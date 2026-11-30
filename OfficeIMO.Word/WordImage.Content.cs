using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Represents an image contained in a WordDocument and provides
    // functionality to insert and manipulate pictures.
    public partial class WordImage : WordElement {

        private WordParagraph? _sourceParagraph;

        /// <summary>Wraps a DrawingML or VML occurrence in its owning story.</summary>
        internal WordImage(WordParagraph paragraph, OfficeXmlNode occurrence) {
            _sourceParagraph = paragraph;
            _document = paragraph._document;
            if (occurrence.Is(WordXml.V, "shape")) {
                SetOccurrence(occurrence);
                if (RelationshipId is string id && GetContainingPart()?.Relationships.Any(
                    relationship => relationship.IsExternal && relationship.Id == id) == true)
                    _externalRelationshipId = id;
            } else {
                SetOccurrence(occurrence);
                _externalRelationshipId = ImageBlipNode.Attribute(WordXml.R, "link");
            }
        }

        /// <summary>
        /// Creates a copy of this image and appends it to the specified paragraph.
        /// The cloned image retains its native representation and establishes relationships in the destination story.
        /// </summary>
        /// <param name="paragraph">The paragraph to append the cloned image to.</param>
        /// <returns>The newly created <see cref="WordImage"/> instance.</returns>
        public WordImage Clone(WordParagraph paragraph) {
            ArgumentNullException.ThrowIfNull(paragraph);
            return CloneToParagraph(paragraph);
        }

        /// <summary>
        /// Extract image from Word Document and save it to file
        /// </summary>
        /// <param name="fileToSave"></param>
        public void Save(string fileToSave) {
            if (ResolveImagePart() == null) {
                throw new InvalidOperationException("Image is linked externally and cannot be saved.");
            }

            if (File.Exists(fileToSave) && new FileInfo(fileToSave).IsReadOnly) {
                throw new IOException($"Failed to save to '{fileToSave}'. The file is read-only.");
            }

            var directory = System.IO.Path.GetDirectoryName(System.IO.Path.GetFullPath(fileToSave));
            if (!string.IsNullOrEmpty(directory) && Directory.Exists(directory)) {
                var dirInfo = new DirectoryInfo(directory);
                if (dirInfo.Attributes.HasFlag(FileAttributes.ReadOnly)) {
                    throw new IOException($"Failed to save to '{fileToSave}'. The directory is read-only.");
                }
            }

            try {
                OfficeFileCommit.WriteAllBytes(fileToSave, ToBytes());
            } catch (UnauthorizedAccessException ex) {
                throw new IOException($"Failed to save to '{fileToSave}'. Access denied or path is read-only.", ex);
            }
        }

        /// <summary>Saves the image to a caller-owned stream.</summary>
        public void Save(Stream stream) => OfficeStreamWriter.WriteAllBytes(stream, ToBytes());

        /// <summary>Saves the image to a file asynchronously.</summary>
        public async Task SaveAsync(string path, CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using Stream source = OpenRead();
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(source, cancellationToken).ConfigureAwait(false);
            await OfficeFileCommit.WriteAllBytesAsync(path, bytes, cancellationToken: cancellationToken).ConfigureAwait(false);
        }

        /// <summary>Saves the image to a caller-owned stream asynchronously.</summary>
        public async Task SaveAsync(Stream stream, CancellationToken cancellationToken = default) {
            using Stream source = OpenRead();
            byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(source, cancellationToken).ConfigureAwait(false);
            await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        }

        /// <summary>
        /// Retrieves the image data as a stream without loading the entire image into memory.
        /// </summary>
        /// <returns>A <see cref="Stream"/> for reading the image bytes.</returns>
        public Stream OpenRead() => ResolveImagePart()?.OpenRead()
            ?? throw new InvalidOperationException("Image is linked externally and cannot be extracted.");

        private WordPartView? ResolveImagePart() {
            if (IsExternal) return null;
            WordPartView? owner = GetContainingPart();
            return RelatedImage(GetSvgRelationshipId()) ?? RelatedImage(RelationshipId);

            WordPartView? RelatedImage(string? id) {
                if (string.IsNullOrEmpty(id) || owner?.PartRelationshipType(id!) != WordPackageView.ImageRelationshipType) return null;
                return owner.GetPartById(id!);
            }
        }

        private string? GetSvgRelationshipId() => GetSvgRelationshipIds().FirstOrDefault();

        private IEnumerable<string> GetSvgRelationshipIds(bool includeInactiveBranches = false) {
            OfficeXmlNode extensions = ImageBlipNode.Child(WordXml.A, "extLst");
            foreach (OfficeXmlNode entry in extensions.Elements(WordXml.A, "ext")) {
                IEnumerable<OfficeXmlNode> content = includeInactiveBranches
                    ? entry.DescendantElements()
                    : WordStoryContent.Descendants(entry, traverseOpaqueWrappers: true);
                foreach (OfficeXmlNode svg in content) {
                    if (!svg.Is(SvgNamespace, "svgBlip") && !svg.Is(WordXml.A14, "svgBlip")) continue;
                    if (svg.Attribute(WordXml.R, "embed") is { Length: > 0 } id) yield return id;
                }
            }
        }

        /// <summary>
        /// Retrieves the image data as a byte array.
        /// </summary>
        /// <returns>Bytes representing the image.</returns>
        public byte[] ToBytes() => ResolveImagePart()?.ReadBytes()
            ?? throw new InvalidOperationException("Image is linked externally and cannot be extracted.");

        /// <summary>Returns the image bytes in a new stream positioned at the beginning.</summary>
        public MemoryStream ToStream() => new MemoryStream(ToBytes());

        /// <summary>
        /// Remove image from a Word Document
        /// </summary>
        public void Remove() {
            OfficeXmlNode image = OccurrenceNode;
            if (image.Parent.IsNone) throw new InvalidOperationException("The image occurrence is no longer attached to the document.");
            WordPartView? owner = GetContainingPart();
            string? relationshipId = _externalRelationshipId ?? RelationshipId;
            string[] svgRelationshipIds = GetSvgRelationshipIds(includeInactiveBranches: true).Distinct(StringComparer.Ordinal).ToArray();
            image.Remove();
            MarkImageChanged();
            if (owner == null) return;

            foreach (string svgRelationshipId in svgRelationshipIds) {
                if (svgRelationshipId != relationshipId) RemoveRelationship(svgRelationshipId);
            }
            if (relationshipId != null && RemoveRelationship(relationshipId)) _externalRelationshipId = null;

            bool RemoveRelationship(string id) {
                string relationshipNamespace = OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.KnownUri(WordXml.R)!;
                if (owner.Root.DescendantElements().Any(node => node.Attributes().Any(
                    attribute => attribute.NamespaceUri == relationshipNamespace && attribute.Value == id))) return false;
                return owner.RemoveImageRelationship(id);
            }
        }

        private void AddImage(WordDocument document, WordParagraph paragraph, Stream imageStream, string fileName,
            double? width, double? height, OfficePresetShapeType shape, WordImageCompressionQuality compressionQuality,
            string description, WordImageTextWrapping wrapImage) {
            _document = document;
            _sourceParagraph = paragraph;
            (WordImageLocation location, string? svgRelationshipId) = Helpers.UseSeekableImageStream(imageStream, stream => {
                if (OfficeImageReader.FromExtension(fileName) != OfficeImageFormat.Svg ||
                    !TryCreateSvgPngFallback(stream, out byte[] svgBytes, out byte[] fallbackPng, out double svgWidth, out double svgHeight)) {
                    return (AddImageToLocation(document, paragraph, stream, fileName, width, height), (string?)null);
                }

                double? pictureWidth = width, pictureHeight = height;
                if (pictureWidth == null && pictureHeight == null) {
                    pictureWidth = svgWidth;
                    pictureHeight = svgHeight;
                } else if (pictureWidth == null) {
                    pictureWidth = svgWidth * pictureHeight!.Value / svgHeight;
                } else if (pictureHeight == null) {
                    pictureHeight = svgHeight * pictureWidth.Value / svgWidth;
                }

                using var png = new MemoryStream(fallbackPng, writable: false);
                WordImageLocation fallback = AddImageToLocation(document, paragraph, png, System.IO.Path.ChangeExtension(fileName, ".png"), pictureWidth, pictureHeight);
                using var svg = new MemoryStream(svgBytes, writable: false);
                WordImageLocation primary = AddImageToLocation(document, paragraph, svg, fileName, pictureWidth, pictureHeight);
                return (fallback, primary.RelationshipId);
            });

            uint id = WordDrawingIdAllocator.Reserve(document, 2U);
            SetOccurrence(CreateDrawing(paragraph, id, PixelsToEmus(location.Width), PixelsToEmus(location.Height),
                location.ImageName, fileName, location.RelationshipId, shape, compressionQuality, description, wrapImage,
                external: false, svgRelationshipId));
        }

        // Renders the PNG fallback blip that Word expects alongside an SVG picture. When the SVG cannot be drawn
        // completely, the picture keeps the SVG as its only blip.
        internal static bool TryCreateSvgPngFallback(Stream imageStream, out byte[] svg, out byte[] png, out double width, out double height) {
            using (var buffer = new MemoryStream()) {
                imageStream.CopyTo(buffer);
                svg = buffer.ToArray();
            }

            imageStream.Position = 0;
            return OfficeIMO.Core.Internal.OfficeSvgPictureFallback.TryCreate(svg, out png, out width, out height);
        }

        internal static WordImageLocation AddImageToLocation(
            WordDocument document,
            WordParagraph paragraph,
            Stream imageStream,
            string fileName,
            double? width = null,
            double? height = null
        ) {
            return WithEmbeddableImage(imageStream, fileName, (embeddedStream, embeddedFileName, imageCharacteristics) => {
                if (width == null || height == null) {
                    if (width != null) {
                        height = imageCharacteristics.Height * width.Value / imageCharacteristics.Width;
                    } else if (height != null) {
                        width = imageCharacteristics.Width * height.Value / imageCharacteristics.Height;
                    } else {
                        width = imageCharacteristics.Width;
                        height = imageCharacteristics.Height;
                    }
                }

                OfficeImageFormat format = imageCharacteristics.Type;
                WordPartView owner = WordPackageView.PartContaining(document, paragraph.ParagraphNode)
                    ?? throw new InvalidOperationException("Paragraph is not in a supported document story.");
                embeddedStream.Position = 0;
                string relationship = document._ownedModel is { } model
                    ? StoreOwnedImage(model, owner.PartName, embeddedStream, format, "/media/")
                    : owner.AddImagePart(OfficeImageInfo.GetMimeType(format), embeddedStream);
                return new WordImageLocation {
                    RelationshipId = relationship,
                    Width = width.Value,
                    Height = height.Value,
                    ImageName = System.IO.Path.GetFileNameWithoutExtension(embeddedFileName)
                };
            });
        }

        /// <summary>Stores an image in the owned package and relates it to the part that uses it.</summary>
        internal static string StoreOwnedImage(WordPackageModel model, string owner, Stream content,
            OfficeImageFormat format, string directory) {
            string extension = OfficeImageInfo.GetDefaultExtension(format);
            string path = directory + "image" + extension;
            for (int suffix = 2; model.Package.PartExists(path); suffix++)
                path = directory + "image" + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture) + extension;

            byte[] image = OfficeStreamReader.ReadRemainingBytes(content);
            string contentType = OfficeImageInfo.GetMimeType(format);
            model.Package.AddDefaultContentType(extension.Substring(1), contentType);
            model.Package.CreateBinaryPart(path,
                model.Package.GetContentType(path) == contentType ? null : contentType, image);
            string relationshipId = model.Package.AddRelationship(owner, WordPackageView.ImageRelationshipType, path,
                id: "R" + Guid.NewGuid().ToString("N").Substring(0, 16));
            model.MarkChanged();
            return relationshipId;
        }

        internal static void ValidateImagePayload(Stream imageStream, string fileName) =>
            WithEmbeddableImage(imageStream, fileName, static (_, _, _) => true);

        internal static TResult WithEmbeddableImage<TResult>(
            Stream imageStream,
            string fileName,
            Func<Stream, string, ImageCharacteristics, TResult> action
        ) {
            return Helpers.UseSeekableImageStream(imageStream, preparedImageStream => {
                using MemoryStream? convertedRaster = ConvertRasterForWord(preparedImageStream);
                Stream embeddedStream = convertedRaster ?? preparedImageStream;
                string embeddedFileName = convertedRaster == null ? fileName : System.IO.Path.ChangeExtension(fileName, ".png");
                ImageCharacteristics imageCharacteristics = Helpers.GetImageCharacteristics(embeddedStream, embeddedFileName);
                if (imageCharacteristics.Width <= 0 || imageCharacteristics.Height <= 0) {
                    throw new InvalidDataException("The stream does not contain a supported image payload.");
                }

                return action(embeddedStream, embeddedFileName, imageCharacteristics);
            });
        }

        private static MemoryStream? ConvertRasterForWord(Stream stream) {
            if (!OfficeImageReader.TryIdentifyByContent(stream, null, out OfficeImageInfo info)
                || info.Format is not (OfficeImageFormat.Webp or OfficeImageFormat.Avif or OfficeImageFormat.Heic)) return null;

            if (info.Format == OfficeImageFormat.Heic) {
                byte[] encoded = OfficeIMO.Core.Internal.OfficeStreamReader.ReadAllBytes(
                    stream, new OfficeRasterDecodeOptions().MaximumEncodedBytes);
                byte[] normalized = OfficeImageReader.NormalizeForEmbedding(encoded, null, out _);
                return new MemoryStream(normalized, writable: false);
            }

            string format = info.Format == OfficeImageFormat.Webp ? "WebP" : "AVIF";
            var options = new OfficeRasterDecodeOptions {
                FrameLossPolicy = OfficeRasterFrameLossPolicy.RejectMultipleFrames
            };
            if (stream.Length > options.MaximumEncodedBytes) {
                throw new InvalidDataException($"The {format} image exceeds the supported encoded byte limit.");
            }
            stream.Position = 0;
            byte[] source = new byte[checked((int)stream.Length)];
            int read = 0;
            while (read < source.Length) {
                int count = stream.Read(source, read, source.Length - read);
                if (count == 0) throw new EndOfStreamException($"The {format} image ended before its declared length.");
                read += count;
            }
            if (!OfficeImagePngConverter.TryConvertToPng(source, options, out byte[] pngBytes, out _)) {
                throw new InvalidDataException($"The {format} image could not be decoded as a static frame for Word.");
            }
            return new MemoryStream(pngBytes, writable: false);
        }

        private void AddExternalImage(WordDocument document, WordParagraph paragraph, Uri uri, double width, double height, OfficePresetShapeType shape, WordImageCompressionQuality compressionQuality, string description, WordImageTextWrapping wrapImage, bool allowFileUri = false) {
            ArgumentNullException.ThrowIfNull(uri);
            if (!uri.IsAbsoluteUri ||
                (!string.Equals(uri.Scheme, Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase) &&
                 !string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) &&
                 !string.Equals(uri.Scheme, Uri.UriSchemeFtp, StringComparison.OrdinalIgnoreCase) &&
                 !(allowFileUri && string.Equals(uri.Scheme, Uri.UriSchemeFile, StringComparison.OrdinalIgnoreCase)) &&
                 !string.Equals(uri.Scheme, "cid", StringComparison.OrdinalIgnoreCase))) {
                throw new ArgumentException("External image URIs must use the HTTP, HTTPS, FTP, or CID scheme.", nameof(uri));
            }

            _document = document;
            _sourceParagraph = paragraph;
            WordPartView owner = WordPackageView.PartContaining(document, paragraph.ParagraphNode)
                ?? throw new InvalidOperationException("Unable to resolve external image relationship owner.");
            _externalRelationshipId = owner.AddExternalRelationship(WordPackageView.ImageRelationshipType, uri.OriginalString);
            uint id = WordDrawingIdAllocator.Reserve(document, 2U);
            SetOccurrence(CreateDrawing(paragraph, id, PixelsToEmus(width), PixelsToEmus(height),
                System.IO.Path.GetFileNameWithoutExtension(uri.ToString()), System.IO.Path.GetFileName(uri.ToString()),
                _externalRelationshipId, shape, compressionQuality, description, wrapImage, external: true, svgRelationship: null));
        }

        private static long PixelsToEmus(double value) => (long)(value * EnglishMetricUnitsPerInch / PixelsPerInch);

        private WordPartView? GetContainingPart() {
            OfficeXmlNode occurrence = OccurrenceNode;
            OfficeXmlNode paragraph = occurrence.Ancestor(WordXml.W, "p");
            // A converter can move the drawing into a hyperlink after its temporary paragraph is removed.
            return WordPackageView.PartContaining(_document, !paragraph.IsNone ? paragraph : _sourceParagraph?.ParagraphNode ?? occurrence);
        }
    }
}
