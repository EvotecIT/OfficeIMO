using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Drawing;
using DocumentFormat.OpenXml.Drawing.Wordprocessing;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using WordDrawing = DocumentFormat.OpenXml.Wordprocessing.Drawing;
using Anchor = DocumentFormat.OpenXml.Drawing.Wordprocessing.Anchor;
using ShapeProperties = DocumentFormat.OpenXml.Drawing.Pictures.ShapeProperties;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using V = DocumentFormat.OpenXml.Vml;

using DocumentFormat.OpenXml.Office2010.Word.Drawing;
using Pic = DocumentFormat.OpenXml.Drawing.Pictures;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Word {
    // Represents an image contained in a WordDocument and provides
    // functionality to insert and manipulate pictures.
    public partial class WordImage : WordElement {

        /// <summary>
        /// Wraps an existing WordDrawing as a WordImage.
        /// </summary>
        internal WordImage(WordDocument document, WordDrawing drawing) {
            _document = document;
            _Image = drawing;

            var initialBlip = GetBlip();
            if (initialBlip != null) {
                if (initialBlip.Link != null) {
                    _externalRelationshipId = initialBlip.Link;
                } else if (initialBlip.Embed?.Value is { Length: > 0 } embedId) {
                    var part = GetContainingPart();
                    _imagePart = (GetSvgRelationshipId() is string svgId && part.TryGetPartById(svgId, out OpenXmlPart? svgPart)
                        ? svgPart : part.GetPartById(embedId)) as ImagePart;
                }
            }

            var picture = GetPicture();
            if (picture != null) {
                var nv = picture.NonVisualPictureProperties;
                if (nv != null) {
                    _title = nv.NonVisualDrawingProperties?.Title;
                    _hidden = nv.NonVisualDrawingProperties?.Hidden?.Value;
                    var nvPic = nv.NonVisualPictureDrawingProperties;
                    if (nvPic != null) {
                        _preferRelativeResize = nvPic.PreferRelativeResize?.Value;
                        var locks = nvPic.PictureLocks;
                        if (locks != null) {
                            _noChangeAspect = locks.NoChangeAspect?.Value;
                            _noCrop = locks.NoCrop?.Value;
                            _noMove = locks.NoMove?.Value;
                            _noResize = locks.NoResize?.Value;
                            _noRotation = locks.NoRotation?.Value;
                            _noSelection = locks.NoSelection?.Value;
                        }
                    }
                }

                var pictureBlip = picture.BlipFill?.Blip;
                if (pictureBlip != null) {
                    var ar = pictureBlip.GetFirstChild<AlphaReplace>();
                    if (ar?.Alpha != null) _fixedOpacity = (int?)(ar.Alpha.Value / 1000);
                    var ai = pictureBlip.GetFirstChild<AlphaInverse>();
                    _alphaInversionColorValue = ai?.GetFirstChild<RgbColorModelHex>()?.Val;
                    var bi = pictureBlip.GetFirstChild<BiLevel>();
                    _blackWhiteThreshold = bi?.Threshold?.Value != null ? (int?)(bi.Threshold.Value / 1000) : null;
                    var blur = pictureBlip.GetFirstChild<Blur>();
                    if (blur != null) { _blurRadius = (int?)blur.Radius?.Value; _blurGrow = blur.Grow?.Value; }
                    var cc = pictureBlip.GetFirstChild<ColorChange>();
                    if (cc != null) {
                        _colorChangeFromValue = cc.ColorFrom?.GetFirstChild<RgbColorModelHex>()?.Val;
                        _colorChangeToValue = cc.ColorTo?.GetFirstChild<RgbColorModelHex>()?.Val;
                    }
                    var cr = pictureBlip.GetFirstChild<ColorReplacement>();
                    _colorReplacementValue = cr?.GetFirstChild<RgbColorModelHex>()?.Val;
                    var duo = pictureBlip.GetFirstChild<Duotone>();
                    if (duo != null) {
                        _duotoneColor1Value = duo.GetFirstChild<RgbColorModelHex>()?.Val;
                        _duotoneColor2Value = duo.Elements<RgbColorModelHex>().Skip(1).FirstOrDefault()?.Val;
                    }
                    _grayScale = pictureBlip.GetFirstChild<Grayscale>() != null;
                    var lum = pictureBlip.GetFirstChild<LuminanceEffect>();
                    if (lum != null) {
                        _luminanceBrightness = lum.Brightness != null ? (int?)(lum.Brightness.Value / 1000) : null;
                        _luminanceContrast = lum.Contrast != null ? (int?)(lum.Contrast.Value / 1000) : null;
                    }
                    var tint = pictureBlip.GetFirstChild<TintEffect>();
                    if (tint != null) {
                        _tintAmount = tint.Amount != null ? (int?)(tint.Amount.Value / 1000) : null;
                        _tintHue = tint.Hue != null ? (int?)(tint.Hue.Value / 60000) : null;
                    }
                    var ext = pictureBlip.GetFirstChild<BlipExtensionList>()?.OfType<BlipExtension>()
                        .FirstOrDefault(e => e.Uri == "{28A0092B-C50C-407E-A947-70E740481C1C}");
                    _useLocalDpi = ext?.GetFirstChild<DocumentFormat.OpenXml.Office2010.Drawing.UseLocalDpi>()?.Val?.Value;
                }
            }
        }

        /// <summary>
        /// Wraps an existing VML image as a WordImage.
        /// </summary>
        internal WordImage(WordDocument document, DocumentFormat.OpenXml.Wordprocessing.Paragraph paragraph, DocumentFormat.OpenXml.Wordprocessing.Run run, V.Shape shape) {
            _document = document;
            _vmlShape = shape;
            _vmlImageData = shape.GetFirstChild<V.ImageData>();
            _Image = new WordDrawing();
            string? relationshipId = _vmlImageData?.RelationshipId?.Value;
            if (!string.IsNullOrEmpty(relationshipId)) {
                var owner = WordPartOwnership.Resolve(document, shape);
                if (owner.TryGetPartById(relationshipId!, out OpenXmlPart? imagePart))
                    _imagePart = imagePart as ImagePart;
                else if (owner.ExternalRelationships.Any(relationship => relationship.Id == relationshipId))
                    _externalRelationshipId = relationshipId;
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
            if (_imagePart == null) {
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
        public Stream OpenRead() {
            ImagePart? part = ResolveImagePart();
            if (part == null) {
                throw new InvalidOperationException("Image is linked externally and cannot be extracted.");
            }

            return part.GetStream(FileMode.Open, FileAccess.Read);
        }

        private ImagePart? ResolveImagePart() {
            // Optimizing a BMP/GIF can change its media carrier while preserving the occurrence's relationship ID.
            // A picture with an SVG extension is that SVG; its ordinary blip is only the raster fallback.
            if (_imagePart != null && (GetSvgRelationshipId() ?? RelationshipId) is string id &&
                GetContainingPart().TryGetPartById(id, out OpenXmlPart? current))
                _imagePart = current as ImagePart;
            return _imagePart;
        }

        private string? GetSvgRelationshipId() {
            OpenXmlElement? svgBlip = GetBlip()?.Descendants().FirstOrDefault(element => element.LocalName == "svgBlip" &&
                (element.NamespaceUri == "http://schemas.microsoft.com/office/drawing/2016/SVG/main" ||
                 element.NamespaceUri == "http://schemas.microsoft.com/office/drawing/2010/main"));
            string? id = svgBlip?.GetAttribute("embed", "http://schemas.openxmlformats.org/officeDocument/2006/relationships").Value;
            return string.IsNullOrEmpty(id) ? null : id;
        }

        /// <summary>
        /// Retrieves the image data as a byte array.
        /// </summary>
        /// <returns>Bytes representing the image.</returns>
        public byte[] ToBytes() {
            using var stream = OpenRead();
            using var ms = new MemoryStream();
            stream.CopyTo(ms);
            return ms.ToArray();
        }

        /// <summary>Returns the image bytes in a new stream positioned at the beginning.</summary>
        public MemoryStream ToStream() => new MemoryStream(ToBytes());

        /// <summary>
        /// Remove image from a Word Document
        /// </summary>
        public void Remove() {
            OpenXmlElement occurrence = _vmlShape ?? (OpenXmlElement)_Image;
            if (occurrence.Parent == null) throw new InvalidOperationException("The image occurrence is no longer attached to the document.");
            OpenXmlPart owner = GetContainingPart();
            ResolveImagePart();
            string? relationshipId = _externalRelationshipId ?? RelationshipId;
            string? svgRelationshipId = GetSvgRelationshipId();
            occurrence.Remove();
            bool IsReferenced(string? id) => id != null && owner.RootElement?.Descendants().Any(element =>
                element.GetAttributes().Any(attribute =>
                    attribute.NamespaceUri == "http://schemas.openxmlformats.org/officeDocument/2006/relationships" &&
                    attribute.Value == id)) == true;
            if (svgRelationshipId != null && svgRelationshipId != relationshipId && !IsReferenced(svgRelationshipId) &&
                owner.TryGetPartById(svgRelationshipId, out OpenXmlPart? svgPart)) {
                owner.DeletePart(svgPart);
                if (ReferenceEquals(svgPart, _imagePart)) _imagePart = null;
            }
            if (IsReferenced(relationshipId)) return;
            if (relationshipId != null && svgRelationshipId != null && _externalRelationshipId == null &&
                owner.TryGetPartById(relationshipId, out OpenXmlPart? fallbackPart)) {
                owner.DeletePart(fallbackPart);
                _imagePart = null;
            } else if (_imagePart != null) {
                owner.DeletePart(_imagePart);
                _imagePart = null;
            } else if (!string.IsNullOrEmpty(_externalRelationshipId)) {
                var rel = owner.ExternalRelationships.FirstOrDefault(r => r.Id == _externalRelationshipId);
                if (rel != null) {
                    owner.DeleteExternalRelationship(rel);
                }
                _externalRelationshipId = null;
            }
        }

        private void AddImage(WordDocument document, WordParagraph paragraph, Stream imageStream, string fileName, double? width, double? height, ShapeTypeValues shape, BlipCompressionValues compressionQuality, string description, WordImageTextWrapping wrapImage) {
            _document = document;
            // Read from the start of a seekable copy so the fallback and the stored SVG use the same bytes,
            // and the caller's stream keeps its position.
            (WordImageLocation imageLocation, string? svgRelationshipId, ImagePart? svgImagePart) = Helpers.UseSeekableImageStream(imageStream, stream => {
                if (OfficeImageReader.FromExtension(fileName) != OfficeImageFormat.Svg ||
                    !TryCreateSvgPngFallback(stream, out byte[] svgBytes, out byte[] fallbackPng, out double svgWidth, out double svgHeight)) {
                    return (AddImageToLocation(document, paragraph, stream, fileName, width, height), (string?)null, (ImagePart?)null);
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

                using var pngStream = new MemoryStream(fallbackPng, writable: false);
                WordImageLocation fallbackLocation = AddImageToLocation(document, paragraph, pngStream, System.IO.Path.ChangeExtension(fileName, ".png"), pictureWidth, pictureHeight);
                using var svgStream = new MemoryStream(svgBytes, writable: false);
                WordImageLocation svgLocation = AddImageToLocation(document, paragraph, svgStream, fileName, pictureWidth, pictureHeight);
                return (fallbackLocation, (string?)svgLocation.RelationshipId, (ImagePart?)svgLocation.ImagePart);
            });

            // The SVG is the picture's content; the ordinary blip carries its PNG fallback.
            this._imagePart = svgImagePart ?? imageLocation.ImagePart;

            //calculate size in emu
            double emuWidth = imageLocation.Width * EnglishMetricUnitsPerInch / PixelsPerInch;
            double emuHeight = imageLocation.Height * EnglishMetricUnitsPerInch / PixelsPerInch;

            var drawing = new WordDrawing();
            uint firstDrawingId = WordDrawingIdAllocator.Reserve(document, 2U);
            UInt32Value docPropertiesId = firstDrawingId;
            uint picturePropertiesId = firstDrawingId + 1U;

            if (wrapImage == WordImageTextWrapping.InLineWithText) {
                var inline = GetInline(emuWidth, emuHeight, docPropertiesId, picturePropertiesId, imageLocation.ImageName, fileName, imageLocation.RelationshipId, shape, compressionQuality, description, svgRelationshipId: svgRelationshipId);
                drawing.Append(inline);
            } else {
                var graphic = GetGraphic(emuWidth, emuHeight, picturePropertiesId, fileName, imageLocation.RelationshipId, shape, compressionQuality, description, svgRelationshipId: svgRelationshipId);
                var anchor = GetAnchor(emuWidth, emuHeight, docPropertiesId, graphic, imageLocation.ImageName, description, wrapImage);
                drawing.Append(anchor);
            }
            this._Image = drawing;
        }

        // Renders the PNG fallback blip that Word expects alongside an SVG picture. When the SVG cannot be drawn
        // completely, the picture keeps the SVG as its only blip.
        private static bool TryCreateSvgPngFallback(Stream imageStream, out byte[] svg, out byte[] png, out double width, out double height) {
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

                var imagePartType = imageCharacteristics.Type;
                var imageName = System.IO.Path.GetFileNameWithoutExtension(embeddedFileName);

                ImagePart imagePart;
                string relationshipId;
                var location = paragraph.Location();
                if (location.GetType() == typeof(Header)) {
                    var part = ((Header)location).HeaderPart ?? throw new InvalidOperationException("Header part is missing.");
                    imagePart = part.AddImagePart(OfficeImageInfo.GetMimeType(imagePartType));
                    relationshipId = part.GetIdOfPart(imagePart);
                } else if (location.GetType() == typeof(Footer)) {
                    var part = ((Footer)location).FooterPart ?? throw new InvalidOperationException("Footer part is missing.");
                    imagePart = part.AddImagePart(OfficeImageInfo.GetMimeType(imagePartType));
                    relationshipId = part.GetIdOfPart(imagePart);
                } else if (location.GetType() == typeof(Document)) {
                    var part = document._wordprocessingDocument.MainDocumentPart ?? throw new InvalidOperationException("MainDocumentPart is missing.");
                    imagePart = part.AddImagePart(OfficeImageInfo.GetMimeType(imagePartType));
                    relationshipId = part.GetIdOfPart(imagePart);
                } else if (location.GetType() == typeof(Footnotes)) {
                    var part = document._wordprocessingDocument.MainDocumentPart?.FootnotesPart ?? throw new InvalidOperationException("FootnotesPart is missing.");
                    imagePart = part.AddImagePart(OfficeImageInfo.GetMimeType(imagePartType));
                    relationshipId = part.GetIdOfPart(imagePart);
                } else if (location.GetType() == typeof(Endnotes)) {
                    var part = document._wordprocessingDocument.MainDocumentPart?.EndnotesPart ?? throw new InvalidOperationException("EndnotesPart is missing.");
                    imagePart = part.AddImagePart(OfficeImageInfo.GetMimeType(imagePartType));
                    relationshipId = part.GetIdOfPart(imagePart);
                } else if (location.GetType() == typeof(Comments)) {
                    var part = document._wordprocessingDocument.MainDocumentPart?.WordprocessingCommentsPart ?? throw new InvalidOperationException("WordprocessingCommentsPart is missing.");
                    imagePart = part.AddImagePart(OfficeImageInfo.GetMimeType(imagePartType));
                    relationshipId = part.GetIdOfPart(imagePart);
                } else {
                    throw new InvalidOperationException("Paragraph is not in a supported document story.");
                }

                embeddedStream.Position = 0;
                imagePart.FeedData(embeddedStream);

                return new WordImageLocation() {
                    ImagePart = imagePart,
                    RelationshipId = relationshipId,
                    Width = width.Value,
                    Height = height.Value,
                    ImageName = imageName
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

        private static TResult WithEmbeddableImage<TResult>(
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

        private void AddExternalImage(WordDocument document, WordParagraph paragraph, Uri uri, double width, double height, ShapeTypeValues shape, BlipCompressionValues compressionQuality, string description, WordImageTextWrapping wrapImage, bool allowFileUri = false) {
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

            var location = paragraph.Location();
            ExternalRelationship rel;
            if (location is Header header) {
                var part = header.HeaderPart ?? throw new InvalidOperationException("Header part is missing.");
                rel = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", uri);
            } else if (location is Footer footer) {
                var part = footer.FooterPart ?? throw new InvalidOperationException("Footer part is missing.");
                rel = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", uri);
            } else if (location is Footnotes) {
                var part = document._wordprocessingDocument.MainDocumentPart?.FootnotesPart ?? throw new InvalidOperationException("FootnotesPart is missing.");
                rel = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", uri);
            } else if (location is Endnotes) {
                var part = document._wordprocessingDocument.MainDocumentPart?.EndnotesPart ?? throw new InvalidOperationException("EndnotesPart is missing.");
                rel = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", uri);
            } else if (location is Comments) {
                var part = document._wordprocessingDocument.MainDocumentPart?.WordprocessingCommentsPart ?? throw new InvalidOperationException("WordprocessingCommentsPart is missing.");
                rel = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", uri);
            } else {
                var part = document._wordprocessingDocument.MainDocumentPart ?? throw new InvalidOperationException("MainDocumentPart is missing.");
                rel = part.AddExternalRelationship("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", uri);
            }

            _externalRelationshipId = rel.Id;

            double emuWidth = width * EnglishMetricUnitsPerInch / PixelsPerInch;
            double emuHeight = height * EnglishMetricUnitsPerInch / PixelsPerInch;

            var drawing = new WordDrawing();
            uint firstDrawingId = WordDrawingIdAllocator.Reserve(document, 2U);
            UInt32Value docPropertiesId = firstDrawingId;
            uint picturePropertiesId = firstDrawingId + 1U;
            if (wrapImage == WordImageTextWrapping.InLineWithText) {
                var inline = GetInline(emuWidth, emuHeight, docPropertiesId, picturePropertiesId, System.IO.Path.GetFileNameWithoutExtension(uri.ToString()), System.IO.Path.GetFileName(uri.ToString()), rel.Id, shape, compressionQuality, description, true);
                drawing.Append(inline);
            } else {
                var graphic = GetGraphic(emuWidth, emuHeight, picturePropertiesId, System.IO.Path.GetFileName(uri.ToString()), rel.Id, shape, compressionQuality, description, true);
                var anchor = GetAnchor(emuWidth, emuHeight, docPropertiesId, graphic, System.IO.Path.GetFileNameWithoutExtension(uri.ToString()), description, wrapImage);
                drawing.Append(anchor);
            }
            _Image = drawing;
        }

        private OpenXmlPart GetContainingPart() => WordPartOwnership.Resolve(_document, _vmlShape ?? (OpenXmlElement)_Image);
    }
}
