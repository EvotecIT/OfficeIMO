using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Selects the watermark building block.</summary>
    internal enum WordWatermarkStyle {
        /// <summary>A text watermark.</summary>
        Text,
        /// <summary>An image watermark.</summary>
        Image
    }

    /// <summary>Represents a watermark stored in a Word building block.</summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed class WordWatermark : WordElement {
        private readonly WordDocument _document;
        private readonly OfficeXmlNode _block;
        // The same watermark in the section's first-page and even-page headers, which follows the changes made here.
        private IReadOnlyList<WordWatermark> _copies = Array.Empty<WordWatermark>();
        internal OfficeXmlNode BlockNode => _document.ReadRetainedNode(_block);
        private OfficeXmlNode Shape => WordFieldInventory.EnumerateFieldContent(FindPicture(BlockNode))
            .FirstOrDefault(node => node.Is(WordXml.V, "shape"));
        /// <summary>The <c>w:pict</c> holding the watermark shape, for checks on the run around it.</summary>
        internal OfficeXmlNode PictureNode => FindPicture(BlockNode);

        /// <summary>Whether the shape's VML style sets <c>visibility:hidden</c>, which Word doesn't paint.</summary>
        internal bool IsShapeHidden => (Shape.Attribute("style") ?? string.Empty).Split(';')
            .Select(component => component.Split(new[] { ':' }, 2))
            .Any(pair => pair.Length == 2 &&
                string.Equals(pair[0].Trim(), "visibility", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(pair[1].Trim(), "hidden", StringComparison.OrdinalIgnoreCase));
        private OfficeXmlNode TextPath => Shape.Child(WordXml.V, "textpath");
        private OfficeXmlNode Fill => Shape.Child(WordXml.V, "fill");

        /// <summary>Gets or sets the watermark text.</summary>
        public string Text {
            get => TextPath.Attribute("string") ?? string.Empty;
            set => SetAttribute(TextPath, "string", value);
        }

        /// <summary>Gets or sets the clockwise rotation in degrees.</summary>
        public double? Rotation {
            get => RotationDegrees;
            set {
                OfficeXmlNode shape = Shape;
                string? style = shape.Attribute("style");
                string? segment = GetStyleSegment(style, "rotation");
                if (segment != null) SetAttribute(shape, "style", style!.Replace(segment, "rotation:" + (value?.ToString(CultureInfo.InvariantCulture) ?? string.Empty)));
            }
        }

        /// <summary>
        /// The exact rotation in degrees. VML allows fractional angles (<c>rotation:315.5</c>); a value that is not a
        /// number reads as no rotation.
        /// </summary>
        internal double? RotationDegrees {
            get {
                string? value = GetStyleComponent(Shape.Attribute("style"), "rotation");
                return value != null && double.TryParse(value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double degrees) &&
                    !double.IsNaN(degrees) && !double.IsInfinity(degrees) ? degrees : null;
            }
        }

        /// <summary>Gets or sets the physical watermark width.</summary>
        public OfficeLength? Width { get => GetLength("width"); set => SetLength("width", value); }
        /// <summary>Gets or sets the physical watermark height.</summary>
        public OfficeLength? Height { get => GetLength("height"); set => SetLength("height", value); }
        /// <summary>Gets or sets the horizontal watermark offset.</summary>
        public OfficeLength? HorizontalOffset { get => GetLength("margin-left"); set => SetLength("margin-left", value); }
        /// <summary>Gets or sets the vertical watermark offset.</summary>
        public OfficeLength? VerticalOffset { get => GetLength("margin-top"); set => SetLength("margin-top", value); }

        /// <summary>Gets or sets the font family used for text.</summary>
        public string? FontFamily {
            get => GetStyleComponent(TextPath.Attribute("style"), "font-family")?.Trim('"');
            set => SetStyle(TextPath, "font-family", "\"" + value + "\"");
        }

        internal bool IsBold => GetStyleComponent(TextPath.Attribute("style"), "font-weight")?.Trim() is "bold" or "bolder" or "700" or "800" or "900";
        internal bool IsItalic => GetStyleComponent(TextPath.Attribute("style"), "font-style")?.Trim() is "italic" or "oblique";

        /// <summary>Gets or sets the watermark text's font size.</summary>
        public OfficeLength? FontSize {
            get => NativeFontSizePoints is double points ? OfficeLength.Points(points) : null;
            set => NativeFontSizePoints = value?.ToPoints();
        }

        /// <summary>Whether the shape is placed against the page instead of its margins, across and down.</summary>
        internal (bool Across, bool Down) OnPage => (IsRelativeToPage("mso-position-horizontal-relative"), IsRelativeToPage("mso-position-vertical-relative"));

        private bool IsRelativeToPage(string key) => GetStyleComponent(Shape.Attribute("style"), key)?.Trim() == "page";

        internal double? NativeFontSizePoints {
            get {
                string? value = GetStyleComponent(TextPath.Attribute("style"), "font-size");
                return value == null ? null : ParseWatermarkStylePoint(value);
            }
            set => SetStyle(TextPath, "font-size", value + "pt");
        }

        /// <summary>Gets or sets the opacity from zero to one. A new picture watermark is washed out until this is set.</summary>
        public double? Opacity {
            get => ParseOpacity(Fill.Attribute("opacity"));
            set {
                if (!value.HasValue) return;
                // Word ignores the fill opacity of a picture and draws only its changed colors.
                if (ImageDataNode is { Exists: true } picture) SetPictureOpacity(picture, Math.Max(0D, Math.Min(1D, value.Value)));
                SetAttribute(Fill, "opacity", OfficeRoundTripText.FormatPositional(value.Value));
            }
        }

        /// <summary>Gets or sets whether the watermark is outlined.</summary>
        public bool Stroked {
            get => ReadVmlBoolean(Shape.Attribute("stroked")) ?? false;
            set {
                OfficeXmlNode shape = Shape;
                if (shape.Attribute("stroked") != null) SetAttribute(shape, "stroked", value ? "true" : "false");
            }
        }

        /// <summary>Gets or sets whether the watermark can be placed inside a cell.</summary>
        public bool? AllowInCell {
            get => ReadVmlBoolean(Shape.Attribute(WordXml.O, "allowincell"));
            set {
                OfficeXmlNode shape = Shape;
                if (!value.HasValue || shape.Attribute(WordXml.O, "allowincell") == null) return;
                shape.SetAttribute(WordXml.O, "allowincell", value.Value ? "true" : "false");
                MarkChanged();
            }
        }

        private static bool? ReadVmlBoolean(string? value) => value switch {
            "t" => true, "f" => false, _ => WordXml.ParseBoolean(value)
        };

        /// <summary>Gets or sets the watermark's fill color.</summary>
        public OfficeColor? Color {
            get => ColorValue is { Length: > 0 } value ? OfficeColor.Parse(value) : null;
            set {
                if (value.HasValue) ColorValue = WordRunColor.Resolve(value.Value, _document).ToRgbHex();
            }
        }

        internal string ColorValue {
            get => Shape.Attribute("fillcolor")?.TrimStart('#') ?? string.Empty;
            set {
                OfficeXmlNode shape = Shape;
                if (shape.Attribute("fillcolor") == null || value == null) return;
                string normalized = Helpers.NormalizeColor(value)
                    ?? throw new ArgumentException("Color value cannot be null or empty.", nameof(value));
                string color = "#" + normalized;
                SetAttribute(shape, "fillcolor", color);
                SetAttribute(Fill, "color", color);
                // Earlier versions also wrote the color to the text path, where the format doesn't allow it.
                OfficeXmlNode text = TextPath;
                SetAttribute(text, "fillcolor", null);
                SetAttribute(text, "strokecolor", null);
            }
        }

        /// <summary>The building-block gallery Word files its watermarks under.</summary>
        internal const string BuildingBlockGallery = "Watermarks";

        /// <summary>Whether the content control is a watermark building block. Unlike <see cref="IsWatermarkBlock"/> this leaves other controls that start with a drawing alone.</summary>
        internal static bool IsBuildingBlock(OfficeXmlNode control) =>
            control.WChild("sdtPr").WChild("docPartObj").WChild("docPartGallery").WVal() == BuildingBlockGallery;

        internal static bool IsWatermarkBlock(OfficeXmlNode block) => block.Is(WordXml.W, "sdt") && !FindPicture(block).IsNone;
        private static OfficeXmlNode FindPicture(OfficeXmlNode block) {
            if (block.IsW("pict")) return block;
            OfficeXmlNode paragraph = block.WChild("sdtContent").WChild("p");
            OfficeXmlNode picture = paragraph.WChild("r").WChild("pict");
            // WordArt that only stands where a watermark does can be part of a control with other content, which removing it would delete.
            return picture.Exists || paragraph.IsNone ? picture : FindParagraphWatermarkPicture(paragraph, IsBuildingBlock(block));
        }

        /// <summary>
        /// Every watermark picture of a header, also those Word wrote without the building-block content control around them.
        /// Rendering uses them; the <see cref="WordHeaderFooter.Watermarks"/> collection keeps listing controls only.
        /// </summary>
        internal static IEnumerable<WordWatermark> FromPictures(WordDocument document, OfficeXmlNode story) =>
            WordFieldInventory.EnumerateFieldContent(story).Where(node => node.IsW("pict") && IsWatermarkPicture(node))
                .Select(picture => new WordWatermark(document, picture));

        private static OfficeXmlNode FindParagraphWatermarkPicture(OfficeXmlNode paragraph, bool includeUnnamed) {
            // A tracked insertion or deletion holds the runs of a watermark added or removed while changes were recorded.
            foreach (OfficeXmlNode run in paragraph.WElements("r").Concat(paragraph.WElements("ins").Concat(paragraph.WElements("del"))
                .SelectMany(change => change.WElements("r")))) {
                // Another picture can stand before the watermark in the same run.
                OfficeXmlNode picture = run.SelectedChildren().FirstOrDefault(child => child.IsW("pict") && IsWatermarkPicture(child, includeUnnamed));
                if (picture.Exists) return picture;
            }
            return default;
        }

        /// <summary>
        /// Word names the shape of every text and picture watermark it writes. Other programs keep only what makes it
        /// one: WordArt behind the text, centred between the margins. In a control other than a watermark's it is a decoration.
        /// </summary>
        internal static bool IsWatermarkPicture(OfficeXmlNode picture) {
            List<OfficeXmlNode> controls = picture.Ancestors().Where(ancestor => ancestor.IsW("sdt")).ToList();
            return IsWatermarkPicture(picture, includeUnnamed: controls.Count == 0 || controls.Any(IsBuildingBlock));
        }

        private static bool IsWatermarkPicture(OfficeXmlNode picture, bool includeUnnamed) {
            OfficeXmlNode shape = WordFieldInventory.EnumerateFieldContent(picture)
                .FirstOrDefault(node => node.Is(WordXml.V, "shape"));
            bool wordArt = shape.Child(WordXml.V, "textpath").Exists;
            if (!wordArt && !shape.Child(WordXml.V, "imagedata").Exists) return false;
            if ((shape.Attribute("id") ?? string.Empty).IndexOf("WaterMark", StringComparison.OrdinalIgnoreCase) >= 0) return true;
            string style = shape.Attribute("style") ?? string.Empty;
            return includeUnnamed && wordArt && style.Contains("z-index:-") && style.Contains("mso-position-horizontal:center") && style.Contains("mso-position-vertical:center");
        }

        private string? ImageId => ImageDataNode.Attribute(WordXml.R, "id");
        internal OfficeXmlNode ImageDataNode => Shape.Child(WordXml.V, "imagedata");
        internal bool HasImage => !string.IsNullOrWhiteSpace(ImageId);

        internal bool TryGetImageBytes(out byte[] bytes, out string? unsupportedReason, CancellationToken cancellationToken = default) {
            bytes = Array.Empty<byte>();
            unsupportedReason = null;
            cancellationToken.ThrowIfCancellationRequested();
            string? id = ImageId;
            if (string.IsNullOrWhiteSpace(id)) {
                unsupportedReason = "Watermark image relationship is missing.";
                return false;
            }
            WordPartView? owner = WordPackageView.PartContaining(_document, BlockNode);
            WordPartView? main = WordPackageView.For(_document).Main;
            WordPartView? image = ImageIn(owner) ?? ImageIn(main);
            if (image == null && main != null) {
                image = main.Parts(WordPackageView.HeaderRelationshipType).Concat(main.Parts(WordPackageView.FooterRelationshipType))
                    .Select(ImageIn).FirstOrDefault(candidate => candidate != null);
            }
            if (image == null) {
                unsupportedReason = "Watermark image relationship '" + id + "' could not be resolved.";
                return false;
            }
            using Stream stream = image.OpenRead();
            bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken);
            if (bytes.Length != 0) return true;
            unsupportedReason = "Watermark image part is empty.";
            return false;

            WordPartView? ImageIn(WordPartView? part) {
                WordPartView? candidate = part?.GetPartById(id!);
                return candidate?.ContentType?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) == true ? candidate : null;
            }
        }

        private OfficeLength? GetLength(string key) {
            string? value = GetStyleComponent(Shape.Attribute("style"), key);
            return value != null && ParseWatermarkStylePoint(value) is double points ? OfficeLength.Points(points) : null;
        }

        private void SetLength(string key, OfficeLength? value) => SetStyle(Shape, key,
            value.HasValue ? OfficeRoundTripText.Format(value.Value.ToPoints(), CultureInfo.InvariantCulture) + "pt" : null);

        private void SetStyle(OfficeXmlNode node, string name, string? value) {
            if (node.IsNone) return;
            Dictionary<string, string> style = ParseStyleMap(node.Attribute("style") ?? string.Empty);
            if (value == null) style.Remove(name);
            else style[name] = value;
            SetAttribute(node, "style", string.Join(";", style.Select(pair => $"{pair.Key}:{pair.Value}")));
        }

        internal static void Validate(WordWatermarkOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            int sources = (options.Text != null ? 1 : 0) + (options.ImagePath != null ? 1 : 0) + (options.ImageBytes != null ? 1 : 0);
            if (sources != 1) throw new ArgumentException("Set exactly one of Text, ImagePath or ImageBytes.", nameof(options));
            if (options.Scale <= 0D || double.IsNaN(options.Scale) || double.IsInfinity(options.Scale)) throw new ArgumentOutOfRangeException(nameof(options), "Scale must be a positive finite number.");
        }

        /// <summary>The picture's bytes, or null for a text watermark. Throws when the picture is missing or can't be read.</summary>
        internal static byte[]? ReadImage(WordWatermarkOptions options) {
            if (options.Text != null) return null;
            // No picture this large can be embedded, so the file is refused before it is read.
            if (options.ImagePath != null && new FileInfo(options.ImagePath).Length > OfficeRasterGuards.MaxEncodedBytes)
                throw new InvalidDataException("The stream does not contain a supported image payload.");
            byte[] bytes = options.ImagePath != null ? File.ReadAllBytes(options.ImagePath) : options.ImageBytes!;
            using var image = new MemoryStream(bytes, writable: false);
            WordImage.ValidateImagePayload(image, options.ImagePath != null ? Path.GetFileName(options.ImagePath) : WordParagraph.ResolveImageFileName(image, null));
            return bytes;
        }

        internal WordWatermark(WordDocument document, WordHeader header, WordWatermarkOptions options, IReadOnlyList<WordWatermark>? copies = null, byte[]? image = null) {
            Validate(options);
            WordWatermarkStyle style = options.Text != null ? WordWatermarkStyle.Text : WordWatermarkStyle.Image;
            _document = document;
            WordInlineStyles.Ensure(document, "Header");
            OfficeXmlNode owner = header.StoryRoot;
            if (owner.IsNone) throw new InvalidOperationException("The watermark story is missing.");
            if (owner.Tree is { } headerTree) header.TrackOwnedParagraphs(headerTree);

            byte[] markup = WordEmbeddedMarkup.GetBuildingBlockMarkup(WordEmbeddedMarkup.Watermarks, style.ToString(), nameof(style));
            OfficeXmlTree template = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            var block = new OfficeXmlNode(template, template.Root);
            document.AssignNewSdtIds(block);
            WordDrawingIdAllocator.Reassign(document, block);
            using Stream? imageStream = image != null ? new MemoryStream(image, writable: false) : options.ImagePath != null ? File.OpenRead(options.ImagePath)
                : options.ImageBytes != null ? new MemoryStream(options.ImageBytes, writable: false) : null;
            _block = document.TrackRetainedNode(WordParagraph.InsertBeforeTerminalExtension(owner, block));
            MarkChanged();

            if (style == WordWatermarkStyle.Text) {
                Text = options.Text!;
            } else {
                OfficeXmlNode paragraph = BlockNode.WChild("sdtContent").WChild("p");
                if (paragraph.IsNone) throw new InvalidOperationException("Missing content block in watermark.");
                string fileName = options.ImagePath != null ? Path.GetFileName(options.ImagePath) : WordParagraph.ResolveImageFileName(imageStream!, null);
                try {
                    SetImage(WordImage.AddImageToLocation(document, WordParagraph.Wrap(document, paragraph), imageStream!, fileName));
                } catch {
                    // Without its picture the block would show the template's text.
                    document.RemoveContentWithOwnedParts(BlockNode);
                    throw;
                }
            }

            if (options.Width.HasValue) Width = options.Width;
            if (options.Height.HasValue) Height = options.Height;
            if (Math.Abs(options.Scale - 1.0) > double.Epsilon) {
                if (Width is OfficeLength scaledWidth) Width = scaledWidth * options.Scale;
                if (Height is OfficeLength scaledHeight) Height = scaledHeight * options.Scale;
            }
            if (options.HorizontalOffset.HasValue) HorizontalOffset = options.HorizontalOffset;
            if (options.VerticalOffset.HasValue) VerticalOffset = options.VerticalOffset;
            if (options.Rotation.HasValue) Rotation = options.Rotation;
            if (options.Opacity.HasValue) Opacity = options.Opacity;
            if (options.Color.HasValue) Color = options.Color;
            if (options.FontFamily != null) FontFamily = options.FontFamily;
            if (options.FontSize.HasValue) FontSize = options.FontSize;
            if (copies != null) _copies = copies;
        }

        internal WordWatermark(WordDocument document, OfficeXmlNode block) {
            _document = document;
            _block = _document.TrackRetainedNode(block);
        }

        // Word turns a channel c into gain * (c - 0.5 + black) + 0.5 + black. These values make that the color over white paper:
        // opacity * c + 1 - opacity.
        private static void SetPictureOpacity(OfficeXmlNode picture, double opacity) {
            picture.SetAttribute("gain", FixedPoint(opacity));
            picture.SetAttribute("blacklevel", FixedPoint(.5D * (1D - opacity) / (1D + opacity)));

            static string FixedPoint(double value) => ((int)Math.Round(value * 65536D)).ToString(CultureInfo.InvariantCulture) + "f";
        }

        private void SetImage(WordImageLocation image) {
            OfficeXmlNode shape = Shape;
            if (shape.IsNone) return;
            shape.RemoveChildren(WordXml.V, "textpath");
            OfficeXmlNode data = WordParagraph.InsertBeforeTerminalExtension(shape, shape.CreateElement(WordXml.V, "imagedata"));
            data.SetAttribute("gain", "19661f");
            data.SetAttribute("blacklevel", "22938f");
            data.SetAttribute(WordXml.O, "title", image.ImageName);
            data.SetAttribute(WordXml.R, "id", image.RelationshipId);
            SetStyle(shape, "width", OfficeRoundTripText.Format(Helpers.ConvertPixelsToPoints(image.Width), CultureInfo.InvariantCulture) + "pt");
            SetStyle(shape, "height", OfficeRoundTripText.Format(Helpers.ConvertPixelsToPoints(image.Height), CultureInfo.InvariantCulture) + "pt");
            MarkChanged();
        }

        /// <summary>Removes this watermark from the document.</summary>
        public void Remove() {
            foreach (WordWatermark copy in _copies) if (copy.BlockNode.Parent.Exists) copy.Remove();
            _copies = Array.Empty<WordWatermark>();
            _document.RemoveContentWithOwnedParts(BlockNode);
            MarkChanged();
        }

        private void SetAttribute(OfficeXmlNode node, string name, string? value) {
            if (node.IsNone) return;
            node.SetAttribute(name, value);
            MarkChanged();
        }

        private void MarkChanged() {
            foreach (WordWatermark copy in _copies) {
                CopyLook(Shape, copy.Shape);
                CopyLook(Fill, copy.Fill);
                CopyLook(TextPath, copy.TextPath);
                // Its picture has a relationship of its own in each header.
                foreach (string name in new[] { "gain", "blacklevel" })
                    if (ImageDataNode.Attribute(name) is { } value && copy.ImageDataNode.Exists) copy.ImageDataNode.SetAttribute(name, value);
            }
            _document._ownedModel?.MarkChanged();
        }

        private static void CopyLook(OfficeXmlNode source, OfficeXmlNode target) {
            if (source.IsNone || target.IsNone) return;
            foreach (OfficeXmlAttribute attribute in source.Attributes()) {
                if (attribute.LocalName is "id" or "spid") continue;
                if (attribute.NamespaceUri.Length == 0) target.SetAttribute(attribute.LocalName, attribute.Value);
                else if (OfficeXmlNamespaces.TryGetKnownId(attribute.NamespaceUri, out int id)) target.SetAttribute(id, attribute.LocalName, attribute.Value);
            }
        }

        private static double? ParseOpacity(string? opacity) {
            if (string.IsNullOrWhiteSpace(opacity)) {
                return null;
            }

            string value = opacity!.Trim();
            double? parsed;
            if (value.EndsWith("%", StringComparison.OrdinalIgnoreCase)) {
                parsed = TryParseDouble(value.Substring(0, value.Length - 1), out double percent) ? percent / 100D : null;
            } else if (value.EndsWith("f", StringComparison.OrdinalIgnoreCase) &&
                       TryParseDouble(value.Substring(0, value.Length - 1), out double fixedPoint)) {
                parsed = fixedPoint / 65536D;
            } else {
                parsed = TryParseDouble(value, out double numeric) ? numeric : null;
            }

            return parsed.HasValue ? Math.Max(0D, Math.Min(1D, parsed.Value)) : null;
        }

        private static bool TryParseDouble(string value, out double result) =>
            OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out result) ||
            OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Trim().Replace(',', '.'), NumberStyles.Float, CultureInfo.InvariantCulture, out result);

        private static string? GetStyleComponent(string? style, string key) {
            var component = GetStyleSegment(style, key);
            return component?.Split(new[] { ':' }, 2).LastOrDefault();
        }

        private static string? GetStyleSegment(string? style, string key) {
            if (style == null) {
                return null;
            }

            return style.Split(';').FirstOrDefault(component => component.StartsWith(key + ":", StringComparison.Ordinal));
        }

        private static Dictionary<string, string> ParseStyleMap(string style) =>
            style.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(part => part.Split(new[] { ':' }, 2))
                .ToDictionary(part => part[0], part => part.Length > 1 ? part[1] : string.Empty);

        private static double? ParseWatermarkStylePoint(string value) {
            string stringValue = value.Trim();
            if (stringValue.EndsWith("pt", StringComparison.OrdinalIgnoreCase)) {
                stringValue = stringValue.Substring(0, stringValue.Length - 2);
                return ParseWatermarkStyleNumber(stringValue);
            }

            if (stringValue.EndsWith("in", StringComparison.OrdinalIgnoreCase)) {
                return ParseWatermarkStyleNumber(stringValue.Substring(0, stringValue.Length - 2)) * 72D;
            }

            if (stringValue.EndsWith("cm", StringComparison.OrdinalIgnoreCase)) {
                return ParseWatermarkStyleNumber(stringValue.Substring(0, stringValue.Length - 2)) * 28.3464566929D;
            }

            if (stringValue.EndsWith("mm", StringComparison.OrdinalIgnoreCase)) {
                return ParseWatermarkStyleNumber(stringValue.Substring(0, stringValue.Length - 2)) * 2.83464566929D;
            }

            if (stringValue.EndsWith("px", StringComparison.OrdinalIgnoreCase)) {
                return ParseWatermarkStyleNumber(stringValue.Substring(0, stringValue.Length - 2)) * 0.75D;
            }

            return ParseWatermarkStyleNumber(stringValue);
        }

        private static double? ParseWatermarkStyleNumber(string stringValue) {
            if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(stringValue, NumberStyles.Float, CultureInfo.InvariantCulture, out double result)) {
                return result;
            }

            stringValue = stringValue.Replace(',', '.');
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(stringValue, NumberStyles.Float, CultureInfo.InvariantCulture, out result)
                ? result
                : null;
        }


    }
}
