#pragma warning disable RS0026 // Each AddImage overload takes a different required image source, so calls stay unambiguous.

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
        /// Adds a watermark to the header.
        /// </summary>
        /// <param name="options">Text or image source, size, position, rotation, opacity, colour and font.</param>
        /// <returns>The created <see cref="WordWatermark"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordWatermark AddWatermark(WordWatermarkOptions options) {
            return new WordWatermark(this._document, this._section, this, options);
        }

        /// <summary>
        /// Adds a text box in a new paragraph of the header.
        /// </summary>
        /// <param name="text">Initial text inside the text box.</param>
        /// <param name="options">Wrapping and VML settings. A DrawingML text box with square wrapping is added by default.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordTextBoxOptions? options = null) {
            return AddParagraph(newRun: true).AddTextBox(text, options);
        }

        /// <summary>
        /// Adds an image to the header.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(path, width, height, options);
        }

        /// <summary>
        /// Adds an image stream to the header without disposing the caller's stream.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(stream, width, height, options);
        }

        /// <summary>
        /// Adds image bytes to the header.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(byte[] imageBytes, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(imageBytes, width, height, options);
        }

        /// <summary>
        /// Adds a preset shape in a new paragraph of the header.
        /// </summary>
        /// <param name="type">Preset geometry of the shape.</param>
        /// <param name="width">Shape width.</param>
        /// <param name="height">Shape height.</param>
        /// <param name="options">Fill, outline, position and VML settings. DrawingML is written by default.</param>
        /// <returns>The created <see cref="WordShape"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordShape AddShape(OfficePresetShapeType type, OfficeLength width, OfficeLength height, WordShapeOptions? options = null) {
            return AddParagraph(newRun: true).AddShape(type, width, height, options);
        }

    }
}
