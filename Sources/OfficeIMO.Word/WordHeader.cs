
namespace OfficeIMO.Word {
    /// <summary>
    /// Represents the collection of headers used within a section.
    /// </summary>
    internal sealed class WordHeaders {
        /// <summary>
        /// Gets or sets the default header.
        /// </summary>
        public WordHeader? Default { get; set; }

        /// <summary>
        /// Gets or sets the header for even pages.
        /// </summary>
        public WordHeader? Even { get; set; }

        /// <summary>
        /// Gets or sets the header for the first page.
        /// </summary>
        public WordHeader? First { get; set; }
    }
    /// <summary>
    /// Represents a single header instance within a section.
    /// </summary>
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public sealed partial class WordHeader : WordHeaderFooter {
        private readonly WordSection _section;

        internal WordHeader(WordDocument document, WordSection section, string? ownedPartName) {
            _document = document;
            _section = section;
            RememberOwnedStory(ownedPartName);
        }

        /// <summary>
        /// Adds a page number field to the header.
        /// </summary>
        /// <param name="wordPageNumberStyle">The numbering style to apply.</param>
        /// <returns>The created <see cref="WordPageNumber"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordPageNumber AddPageNumber(WordPageNumberStyle wordPageNumberStyle) {
            var pageNumber = new WordPageNumber(_document, this, wordPageNumberStyle);
            return pageNumber;
        }

        /// <summary>
        /// Removes headers from the specified <see cref="WordDocument"/>.
        /// When no <paramref name="types"/> are provided all headers are removed.
        /// </summary>
        /// <param name="document">Document to operate on.</param>
        /// <param name="types">Header types to remove.</param>
        public static void RemoveHeaders(WordDocument document, params OfficeHeaderFooterKind[] types) {
            if (!document.TryRemoveOwnedRunningStories(header: true, types)) {
                if (document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
                throw new InvalidOperationException("A read-only document's headers cannot be removed.");
            }
        }

        /// <summary>
        /// Adds a watermark to the header.
        /// </summary>
        /// <param name="watermarkStyle">Watermark style.</param>
        /// <param name="textOrFilePath">Text or image path for the watermark.</param>
        /// <param name="horizontalOffset">Optional signed horizontal offset.</param>
        /// <param name="verticalOffset">Optional signed vertical offset.</param>
        /// <param name="scale">Scale factor for width and height.</param>
        /// <returns>The created <see cref="WordWatermark"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordWatermark AddWatermark(WordWatermarkStyle watermarkStyle, string textOrFilePath, global::OfficeIMO.OfficeLength? horizontalOffset = null, global::OfficeIMO.OfficeLength? verticalOffset = null, double scale = 1.0) {
            return new WordWatermark(this._document, this._section, this, watermarkStyle, textOrFilePath, horizontalOffset, verticalOffset, scale);
        }

        /// <summary>
        /// Adds a text box to the header.
        /// </summary>
        /// <param name="text">Text contained in the text box.</param>
        /// <param name="wrapTextImage">Wrapping style.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordImageTextWrapping wrapTextImage = WordImageTextWrapping.Square) {
            WordTextBox wordTextBox = new WordTextBox(this._document, this, text, wrapTextImage);
            return wordTextBox;
        }

        /// <summary>
        /// Adds a VML text box to the header.
        /// </summary>
        public WordTextBox AddTextBoxVml(string text) {
            var paragraph = AddParagraph(newRun: true);
            return paragraph.AddTextBoxVml(text);
        }

        /// <summary>
        /// Adds an image to the header.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(path, width, height, options);
        }

        /// <summary>
        /// Adds a VML shape to the header.
        /// </summary>
        /// <param name="shapeType">Type of shape to create.</param>
        /// <param name="width">Width or line end X.</param>
        /// <param name="height">Height or line end Y.</param>
        /// <param name="fillColor">Fill color; white when omitted.</param>
        /// <param name="strokeColor">Stroke color; black when omitted.</param>
        /// <param name="strokeWeight">Stroke thickness; one point when omitted.</param>
        /// <param name="arcSize">Corner roundness fraction for rounded rectangles.</param>
        [PowerForge.Fluent.FluentScope]
        public WordShape AddShape(WordShapeType shapeType, OfficeLength width, OfficeLength height,
            OfficeColor? fillColor = null, OfficeColor? strokeColor = null, OfficeLength? strokeWeight = null, double arcSize = 0.25) {
            return AddParagraph(newRun: true).AddShape(shapeType, width, height, fillColor, strokeColor, strokeWeight, arcSize);
        }

        /// <summary>
        /// Adds a DrawingML shape to the header.
        /// </summary>
        /// <param name="shapeType">Type of shape to create.</param>
        /// <param name="width">Width.</param>
        /// <param name="height">Height.</param>
        public WordShape AddShapeDrawing(WordShapeType shapeType, OfficeLength width, OfficeLength height) {
            return AddParagraph(newRun: true).AddShapeDrawing(shapeType, width, height);
        }
    }
}
