using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents the document background settings.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordBackground {

        internal WordDocument _document;

        /// <summary>
        /// Gets or sets the background color; automatic or missing colours return <see langword="null"/>.
        /// </summary>
        public OfficeIMO.OfficeColor? Color {
            get {
                string? value = _document.SettingsDocumentRoot.WChild("background").WAttr("color");
                return value != null && OfficeIMO.OfficeColor.TryParse(value, OfficeColorSyntax.Hex, out OfficeIMO.OfficeColor color) ? color : null;
            }
            set => _document.Settings.BackgroundColor = value;
        }

        /// <summary>
        /// Creates a background manager for the specified document.
        /// </summary>
        /// <param name="document">Parent document.</param>
        internal WordBackground(WordDocument document) {
            _document = document;

            _document.Background = this;
        }

        /// <summary>
        /// Creates a background with the specified color.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="color">Initial color.</param>
        internal WordBackground(WordDocument document, OfficeIMO.OfficeColor color) {
            _document = document;

            WordNativeColor native = WordNativeColor.From(color, document);
            OfficeXmlNode body = document.SettingsDocumentRoot.WChild("body");
            OfficeXmlNode background = body.CreateElement(WordXml.W, "background");
            native.WriteTo(background, "color");
            body.Append(background);
            document._ownedModel?.MarkChanged();
        }
        /// <summary>
        /// Sets the background color using a <see cref="OfficeIMO.OfficeColor"/>.
        /// </summary>
        /// <param name="color">Color value.</param>
        /// <returns>The current instance.</returns>
        internal WordBackground SetColor(OfficeIMO.OfficeColor color) {
            this.Color = color;
            return this;
        }

        /// <summary>
        /// Sets the background image for the document.
        /// </summary>
        /// <param name="path">Path to the image file.</param>
        /// <param name="width">Optional physical width of the image. Word repeats the picture at its own size whatever is stored here.</param>
        /// <param name="height">Optional physical height of the image. Word repeats the picture at its own size whatever is stored here.</param>
        /// <returns>The current instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordBackground SetImage(string path, OfficeLength? width = null, OfficeLength? height = null) {
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            return SetImageCore(stream, System.IO.Path.GetFileName(path), width, height);
        }

        /// <summary>
        /// Sets the background image for the document from image bytes; the format is read from the content.
        /// </summary>
        /// <param name="imageBytes">Image data.</param>
        /// <param name="width">Optional physical width of the image. Word repeats the picture at its own size whatever is stored here.</param>
        /// <param name="height">Optional physical height of the image. Word repeats the picture at its own size whatever is stored here.</param>
        /// <returns>The current instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordBackground SetImage(byte[] imageBytes, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(imageBytes);
            using var stream = new MemoryStream(imageBytes, writable: false);
            return SetImage(stream, width, height);
        }

        /// <summary>
        /// Sets the background image for the document from a stream without disposing it; the format is read from the content.
        /// </summary>
        /// <param name="imageStream">Stream containing image data.</param>
        /// <param name="width">Optional physical width of the image. Word repeats the picture at its own size whatever is stored here.</param>
        /// <param name="height">Optional physical height of the image. Word repeats the picture at its own size whatever is stored here.</param>
        /// <returns>The current instance.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordBackground SetImage(Stream imageStream, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(imageStream);
            return SetImageCore(imageStream, WordParagraph.ResolveImageFileName(imageStream, null), width, height);
        }

        private WordBackground SetImageCore(Stream imageStream, string fileName, OfficeLength? width, OfficeLength? height) {
            ArgumentNullException.ThrowIfNull(imageStream);
            if (string.IsNullOrEmpty(fileName)) throw new ArgumentNullException(nameof(fileName));

            if (_document.FileOpenAccess == FileAccess.Read) throw new IOException("Cannot modify readonly container");

            OfficeXmlNode settings = _document.GetSettingsRoot(create: true);
            OfficeXmlNode document = _document.SettingsDocumentRoot;
            OfficeXmlNode body = document.WChild("body");
            if (settings.IsNone || body.IsNone) throw new InvalidOperationException("Document settings or body are unavailable.");

            // The image only needs a paragraph for its relationship owner.
            // A detached paragraph belongs to the main part without ever appearing in the body.
            WordParagraph paragraph = WordParagraph.Wrap(_document, body.CreateElement(WordXml.W, "p"));
            WordImageLocation image = WordImage.AddImageToLocation(_document, paragraph, imageStream, fileName, width?.ToPixels(), height?.ToPixels());

            WordSettingsXml.SetChild(settings, settings.CreateElement(WordXml.W, "displayBackgroundShape"), WordSettingsXml.SettingsOrder);
            OfficeXmlNode background = WordSettingsXml.EnsureChild(document, "background", WDocumentView.Order);
            background.RemoveChildren(WordXml.W, "drawing");
            background.RemoveChildren(WordXml.V, "background");
            // Word leaves the page white when the background has a picture but no color.
            if (background.WAttr("color") is null or "auto") background.SetAttribute(WordXml.W, "color", "FFFFFF");
            // The page background is the one place where Word still reads only a VML fill.
            OfficeXmlNode shape = background.InsertBefore(background.CreateElement(WordXml.V, "background"), background.FirstChild);
            shape.SetAttribute("id", "_x0000_s1025");
            shape.SetAttribute(WordXml.O, "bwmode", "white");
            OfficeXmlNode fill = shape.Append(shape.CreateElement(WordXml.V, "fill"));
            fill.SetAttribute(WordXml.R, "id", image.RelationshipId);
            fill.SetAttribute(WordXml.O, "title", Path.GetFileNameWithoutExtension(fileName));
            fill.SetAttribute("recolor", "t");
            fill.SetAttribute("type", "frame");
            if (width.HasValue || height.HasValue)
                fill.SetAttribute("size", FormatPoints(width ?? OfficeLength.Pixels(image.Width)) + "," + FormatPoints(height ?? OfficeLength.Pixels(image.Height)));
            _document._ownedModel?.MarkChanged();

            return this;
        }

        private static string FormatPoints(OfficeLength length) =>
            Core.Internal.OfficeRoundTripText.FormatPositional(length.ToPoints()) + "pt";
    }
}
