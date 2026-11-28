using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word {
    /// <summary>
    /// Represents the document background settings.
    /// </summary>
    public class WordBackground {

        internal WordDocument _document;

        /// <summary>
        /// Gets or sets the background color; automatic or missing colours return <see langword="null"/>.
        /// </summary>
        public OfficeIMO.OfficeColor? Color {
            get {
                var mainPart = _document._wordprocessingDocument.MainDocumentPart;
                string? value = mainPart?.Document?.DocumentBackground?.Color?.Value;
                return value != null && OfficeIMO.OfficeColor.TryParseHex(value, out OfficeIMO.OfficeColor color)
                    ? color
                    : null;
            }
            set {
                _ = _document.Settings;
                var mainPart = _document._wordprocessingDocument.MainDocumentPart;
                var settings = mainPart?.DocumentSettingsPart?.Settings;
                if (settings != null) {
                    settings.DisplayBackgroundShape = new DisplayBackgroundShape();
                }
                if (mainPart?.Document?.DocumentBackground == null) {
                    mainPart!.Document!.DocumentBackground = new DocumentBackground();
                }
                mainPart!.Document!.DocumentBackground!.Color = value?.ToRgbHex();
            }
        }

        /// <summary>
        /// Creates a background manager for the specified document.
        /// </summary>
        /// <param name="document">Parent document.</param>
        public WordBackground(WordDocument document) {
            _document = document;

            _document.Background = this;
        }

        /// <summary>
        /// Creates a background with the specified color.
        /// </summary>
        /// <param name="document">Parent document.</param>
        /// <param name="color">Initial color.</param>
        public WordBackground(WordDocument document, OfficeIMO.OfficeColor color) {
            _document = document;

            DocumentBackground documentBackground = new DocumentBackground() { Color = color.ToRgbHex() };

            document._document.Body!.Append(documentBackground);

            //DocumentBackground documentBackground2 = new DocumentBackground() { Color = "BF8F00", ThemeColor = ThemeColorValues.Accent4, ThemeShade = "BF" };
        }
        /// <summary>
        /// Sets the background color using a <see cref="OfficeIMO.OfficeColor"/>.
        /// </summary>
        /// <param name="color">Color value.</param>
        /// <returns>The current instance.</returns>
        public WordBackground SetColor(OfficeIMO.OfficeColor color) {
            this.Color = color;
            return this;
        }

        /// <summary>
        /// Sets the background image for the document.
        /// </summary>
        /// <param name="filePath">Path to the image file.</param>
        /// <param name="width">Optional physical width of the image.</param>
        /// <param name="height">Optional physical height of the image.</param>
        /// <returns>The current instance.</returns>
        public WordBackground SetImage(string filePath, OfficeLength? width = null, OfficeLength? height = null) {
            using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            return SetImage(stream, System.IO.Path.GetFileName(filePath), width, height);
        }

        /// <summary>
        /// Sets the background image for the document.
        /// </summary>
        /// <param name="imageStream">Stream containing image data.</param>
        /// <param name="fileName">Name of the image file.</param>
        /// <param name="width">Optional physical width of the image.</param>
        /// <param name="height">Optional physical height of the image.</param>
        /// <returns>The current instance.</returns>
        public WordBackground SetImage(Stream imageStream, string fileName, OfficeLength? width = null, OfficeLength? height = null) {
            ArgumentNullException.ThrowIfNull(imageStream);
            if (string.IsNullOrEmpty(fileName)) throw new ArgumentNullException(nameof(fileName));

            _ = _document.Settings;
            Settings settings = _document._wordprocessingDocument.MainDocumentPart?.DocumentSettingsPart?.Settings
                ?? throw new InvalidOperationException("Document settings are unavailable.");

            var paragraph = new DocumentFormat.OpenXml.Wordprocessing.Paragraph();
            _document._document.Body!.Append(paragraph);
            var wordParagraph = new WordParagraph(_document, paragraph);
            var wordImage = new WordImage(_document, wordParagraph, imageStream, fileName, width?.ToPixels(), height?.ToPixels(), WordImageTextWrapping.BehindText);
            paragraph.Remove();

            settings.DisplayBackgroundShape = new DisplayBackgroundShape();
            if (_document._wordprocessingDocument.MainDocumentPart!.Document!.DocumentBackground == null) {
                _document._wordprocessingDocument.MainDocumentPart!.Document!.DocumentBackground = new DocumentBackground();
            }

            var background = _document._wordprocessingDocument.MainDocumentPart!.Document!.DocumentBackground!;
            background.RemoveAllChildren<DocumentFormat.OpenXml.Wordprocessing.Drawing>();
            background.Color = null;
            var drawingContainer = new DocumentFormat.OpenXml.Wordprocessing.Run();
            var drawing = (DocumentFormat.OpenXml.Wordprocessing.Drawing)OfficeXmlNode.FromSdk(drawingContainer)
                .Append(wordImage.ImageDrawingNode.Clone()).SdkElement!;
            drawing.Remove();
            background.Append(drawing);

            return this;
        }
    }
}
