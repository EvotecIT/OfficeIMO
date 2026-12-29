using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Represents a picture in a Word document.</summary>
    public sealed partial class WordImage : WordElement {
        private const double EnglishMetricUnitsPerInch = 914400;
        private const double PixelsPerInch = 96;
        private const int DrawingAngleUnitsPerDegree = 60000;

        private WordDrawingOccurrence _occurrence;
        private bool _isVmlOccurrence;
        private string? _externalRelationshipId;
        private WordDocument _document = null!;

        /// <summary>The document that owns this image, available even when the occurrence is detached.</summary>
        internal WordDocument Document => _document;
        private int? _cropTop;
        private int? _cropBottom;
        private int? _cropLeft;
        private int? _cropRight;
        private WordImageFillMode _fillMode = WordImageFillMode.Stretch;
        private bool? _useLocalDpi;
        private string? _title;
        private bool? _hidden;
        private bool? _preferRelativeResize;
        private bool? _noChangeAspect;
        private bool? _noCrop;
        private bool? _noMove;
        private bool? _noResize;
        private bool? _noRotation;
        private bool? _noSelection;
        private int? _fixedOpacity;
        private string? _alphaInversionColorValue;
        private int? _blackWhiteThreshold;
        private int? _blurRadius;
        private bool? _blurGrow;
        private string? _clearedColorChangeSide;
        private string? _colorReplacementValue;
        private int? _clearedDuotoneColor;
        private bool? _grayScale;

        internal OfficeXmlNode ImageDrawingNode => _isVmlOccurrence ? default : OccurrenceNode;
        internal OfficeXmlNode ImageVmlNode => _isVmlOccurrence ? OccurrenceNode : default;

        internal void AppendDrawingTo(WordParagraph paragraph) {
            OfficeXmlNode drawing = ImageDrawingNode;
            _sourceParagraph = paragraph;
            SetOccurrence(paragraph.AppendInlineDrawing(drawing));
        }

        internal OfficeXmlNode OccurrenceNode => _occurrence.Node;

        private void SetOccurrence(OfficeXmlNode occurrence) {
            _occurrence = new WordDrawingOccurrence(_sourceParagraph, occurrence);
            _isVmlOccurrence = occurrence.Is(WordXml.V, "shape");
        }

        private OfficeXmlNode VmlImageData => ImageVmlNode.Child(WordXml.V, "imagedata");
        internal OfficeXmlNode ImageBlipNode => ImagePicture.Child(WordXml.Pic, "blipFill").Child(WordXml.A, "blip");
        private OfficeXmlNode ImageTransform => ImageShapeProperties.Child(WordXml.A, "xfrm");
        private OfficeXmlNode ImageShapeProperties => ImagePicture.Child(WordXml.Pic, "spPr");
        private OfficeXmlNode PictureProperties => ImagePicture.Child(WordXml.Pic, "nvPicPr").Child(WordXml.Pic, "cNvPr");
        private OfficeXmlNode FrameProperties => ImageFrame.Child(WordXml.Wp, "docPr");

        /// <summary>Gets or sets the compression quality for embedded images.</summary>
        public WordImageCompressionQuality? CompressionQuality {
            get {
                string? token = ImageBlipNode.Attribute("cstate");
                return token == null ? null : WordXmlEdits.Token(
                    WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordImageCompressionQuality state), state, token);
            }
            set => SetPictureAttribute(ImageBlipNode, "cstate", value?.ToOpenXmlToken());
        }

        /// <summary>Gets the relationship identifier of the embedded picture.</summary>
        public string? RelationshipId => VmlImageData.Attribute(WordXml.R, "id") ?? ImageBlipNode.Attribute(WordXml.R, "embed");

        /// <summary>Gets the relationship identifier of an externally linked image.</summary>
        public string? ExternalRelationshipId => _externalRelationshipId;

        /// <summary>Indicates whether the image is stored outside the package.</summary>
        public bool IsExternal => _externalRelationshipId != null;

        /// <summary>Gets the content type of an embedded image.</summary>
        public string ContentType => ResolveImagePart()?.ContentType ?? string.Empty;

        /// <summary>Gets the URI of the externally linked image.</summary>
        public Uri? ExternalUri {
            get {
                string? id = _externalRelationshipId;
                if (id == null) return null;
                string? target = GetContainingPart()?.Relationships.FirstOrDefault(relationship => relationship.IsExternal && relationship.Id == id).Target;
                return Uri.TryCreate(target, UriKind.RelativeOrAbsolute, out Uri? uri) ? uri : null;
            }
        }

        /// <summary>Gets or sets the original source path.</summary>
        public string FilePath { get; set; } = string.Empty;

        /// <summary>Gets or sets the image's file name.</summary>
        public string? FileName {
            get {
                if (!_isVmlOccurrence) return PictureProperties.Attribute("name");
                string? title = VmlImageData.Attribute(WordXml.O, "title");
                return !string.IsNullOrWhiteSpace(title) ? title : ResolveImagePart()?.PartName.Split('/').LastOrDefault();
            }
            set {
                ArgumentNullException.ThrowIfNull(value);
                if (!_isVmlOccurrence) SetPictureAttribute(PictureProperties, "name", value);
                else if (!VmlImageData.IsNone) {
                    VmlImageData.SetAttribute(WordXml.O, "title", value);
                    MarkImageChanged();
                }
            }
        }

        /// <summary>Gets or sets the image's alternative text.</summary>
        public string? AltText {
            get => !_isVmlOccurrence ? FrameProperties.Attribute("descr") : ImageVmlNode.Attribute("alt");
            set {
                if (!_isVmlOccurrence) SetPictureAttribute(EditFrameProperties(), "descr", value);
                else SetPictureAttribute(ImageVmlNode, "alt", string.IsNullOrEmpty(value) ? null : value);
            }
        }

        /// <summary>Gets or sets the image's accessible title.</summary>
        public string? AltTextTitle {
            get => _title = FrameProperties.Attribute("title");
            set {
                _title = value;
                string? token = string.IsNullOrEmpty(value) ? null : value;
                SetPictureAttribute(EditFrameProperties(), "title", token);
                SetPictureAttribute(PictureProperties, "title", token);
            }
        }

        /// <summary>
        /// Gets or sets whether the picture is decorative, so assistive technology skips it and accessibility checks
        /// don't ask for alternative text. Only DrawingML pictures store the flag; VML pictures read as not decorative.
        /// </summary>
        public bool Decorative {
            get {
                if (_isVmlOccurrence) return false;
                OfficeXmlNode flag = FrameProperties.Child(WordXml.A, "extLst").Elements(WordXml.A, "ext")
                    .Where(extension => string.Equals(extension.Attribute("uri"), DecorativeExtensionUri, StringComparison.OrdinalIgnoreCase))
                    .Select(extension => extension.Child(DecorativeNamespace, "decorative"))
                    .FirstOrDefault(node => !node.IsNone);
                return !flag.IsNone && WordXml.ParseBoolean(flag.Attribute("val")) == true;
            }
            set {
                if (_isVmlOccurrence) {
                    if (value) throw new NotSupportedException("Only DrawingML pictures can be marked decorative.");
                    return;
                }
                OfficeXmlNode properties = EditFrameProperties();
                if (properties.IsNone) return;
                OfficeXmlNode list = properties.Child(WordXml.A, "extLst");
                foreach (OfficeXmlNode extension in list.Elements(WordXml.A, "ext").ToList()) {
                    if (string.Equals(extension.Attribute("uri"), DecorativeExtensionUri, StringComparison.OrdinalIgnoreCase)) extension.Remove();
                }
                if (value) {
                    if (list.IsNone) list = properties.Append(properties.CreateElement(WordXml.A, "extLst"));
                    OfficeXmlNode extension = list.Append(list.CreateElement(WordXml.A, "ext"));
                    extension.SetAttribute("uri", DecorativeExtensionUri);
                    extension.Append(extension.CreateElement(DecorativeNamespace, "decorative", "adec")).SetAttribute("val", "1");
                } else if (!list.IsNone && !list.HasChildren()) {
                    list.Remove();
                }
                MarkImageChanged();
            }
        }

        private const string DecorativeExtensionUri = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
        private const string DecorativeNamespace = "http://schemas.microsoft.com/office/drawing/2017/decorative";

        /// <summary>Gets or sets whether the picture is hidden.</summary>
        public bool? Hidden {
            get => _hidden = WordXml.ParseBoolean(FrameProperties.Attribute("hidden"));
            set {
                _hidden = value;
                string? token = XmlBoolean(value);
                SetPictureAttribute(EditFrameProperties(), "hidden", token);
                SetPictureAttribute(PictureProperties, "hidden", token);
            }
        }

        /// <summary>Gets or sets the shape type used to display the image.</summary>
        public OfficePresetShapeType? ShapeType {
            get {
                string? token = ImageShapeProperties.Child(WordXml.A, "prstGeom").Attribute("prst");
                return token == null ? null : WordXmlEdits.Token(
                    WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out OfficePresetShapeType value), value, token);
            }
            set => SetPictureAttribute(ImageShapeProperties.Child(WordXml.A, "prstGeom"), "prst", value?.ToOpenXmlToken());
        }

        /// <summary>Gets or sets the image's black-and-white mode.</summary>
        public WordImageBlackWhiteMode? BlackWhiteMode {
            get {
                string? token = ImageShapeProperties.Attribute("bwMode");
                return token == null ? null : WordXmlEdits.Token(
                    WordOpenXmlValueTypeExtensions.TryParseOpenXmlValue(token, out WordImageBlackWhiteMode value), value, token);
            }
            set {
                if (value.HasValue) SetPictureAttribute(ImageShapeProperties, "bwMode", value.Value.ToOpenXmlToken());
            }
        }

        /// <summary>Gets or sets whether the image is vertically flipped.</summary>
        public bool? VerticalFlip {
            get => WordXml.ParseBoolean(ImageTransform.Attribute("flipV"));
            set => WriteFlip(value, "flipV");
        }

        /// <summary>Gets or sets whether the image is horizontally flipped.</summary>
        public bool? HorizontalFlip {
            get => WordXml.ParseBoolean(ImageTransform.Attribute("flipH"));
            set => WriteFlip(value, "flipH");
        }

        /// <summary>Gets or sets the image's clockwise rotation in degrees.</summary>
        public double? Rotation {
            get => ImageTransform.Int32Attribute("rot") is int rot ? rot / (double)DrawingAngleUnitsPerDegree : null;
            set {
                OfficeXmlNode frame = ImageFrame;
                (long, long) room = WordRotatedFrame.Room(frame, Rotation);
                WriteRotation(value);
                if (!frame.IsNone) WordRotatedFrame.Update(frame, room, WordRotatedFrame.Room(frame, Rotation));
            }
        }

        private void WriteRotation(double? value) {
            if (!value.HasValue) {
                SetPictureAttribute(ImageTransform, "rot", null);
                return;
            }
            int angle = checked((int)Math.Round(value.Value * DrawingAngleUnitsPerDegree, MidpointRounding.AwayFromZero));
            OfficeXmlNode picture = ImagePicture;
            OfficeXmlNode shape = ImageShapeProperties;
            if (shape.IsNone && !picture.IsNone)
                shape = WordParagraph.InsertBeforeTerminalExtension(picture, picture.CreateElement(WordXml.Pic, "spPr"));
            if (!shape.IsNone)
                SetPictureAttribute(shape.GetOrPrependChild(WordXml.A, "xfrm"), "rot", angle.ToString(CultureInfo.InvariantCulture));
        }

        private void WriteFlip(bool? value, string name) {
            OfficeXmlNode shape = ImageShapeProperties;
            if (value.HasValue && !shape.IsNone)
                SetPictureAttribute(shape.GetOrPrependChild(WordXml.A, "xfrm"), name, XmlBoolean(value));
        }

        private OfficeXmlNode EditFrameProperties() {
            OfficeXmlNode frame = ImageFrame;
            OfficeXmlNode properties = FrameProperties;
            if (!properties.IsNone || !frame.Is(WordXml.Wp, "inline")) return properties;
            OfficeXmlNode reference = frame.Child(WordXml.Wp, "cNvGraphicFramePr");
            if (reference.IsNone) reference = frame.Child(WordXml.A, "graphic");
            if (reference.IsNone) return WordParagraph.InsertBeforeTerminalExtension(frame, frame.CreateElement(WordXml.Wp, "docPr"));
            return frame.InsertBefore(frame.CreateElement(WordXml.Wp, "docPr"), reference);
        }

        private static string? XmlBoolean(bool? value) => value.HasValue ? value.Value ? "1" : "0" : null;

        private void SetPictureAttribute(OfficeXmlNode element, string name, string? value) {
            if (element.IsNone) return;
            element.SetAttribute(name, value);
            MarkImageChanged();
        }

        private void MarkImageChanged() {
            if (OccurrenceNode.Tree != null) _document._ownedModel?.MarkChanged();
        }
    }
}
