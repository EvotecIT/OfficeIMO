using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Adds public operations for working with sections.
    public partial class WordSection {
        /// <summary>
        /// Adds a new paragraph to the section.
        /// </summary>
        /// <param name="newRun">Whether to create a run within the paragraph.</param>
        /// <returns>The created paragraph.</returns>
        public WordParagraph AddParagraph(bool newRun) {
            return AddOwnedSectionParagraph(newRun);
        }

        /// <summary>
        /// Adds a new paragraph containing the specified text.
        /// </summary>
        /// <param name="text">Text to place in the paragraph.</param>
        /// <returns>The created paragraph.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddParagraph(string text = "") {
            WordParagraph paragraph = AddOwnedSectionParagraph(newRun: false);
            if (!string.IsNullOrEmpty(text)) paragraph.Text = text;
            return paragraph;
        }

        /// <summary>
        /// Adds a table to the section.
        /// </summary>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Table style to apply.</param>
        [PowerForge.Fluent.FluentScope]
        public WordTable AddTable(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            WordPackageModel model = _document.Model;
            WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
            OfficeXmlNode boundary = RequireOwnedBodyBoundary(body);
            if (boundary.Is(SectionNamespace, "sectPr")) PlaceFinalSection(body, boundary);
            return WordTable.InsertAuthoredTable(_document, body, boundary, rows, columns, tableStyle);
        }

        /// <summary>
        /// Adds a watermark to the section.
        /// </summary>
        /// <param name="watermarkStyle">Watermark style.</param>
        /// <param name="textOrFilePath">Text or image file path.</param>
        /// <param name="horizontalOffset">Optional signed horizontal offset.</param>
        /// <param name="verticalOffset">Optional signed vertical offset.</param>
        /// <param name="scale">Scale factor for width and height.</param>
        /// <returns>The created <see cref="WordWatermark"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordWatermark AddWatermark(WordWatermarkStyle watermarkStyle, string textOrFilePath, global::OfficeIMO.OfficeLength? horizontalOffset = null, global::OfficeIMO.OfficeLength? verticalOffset = null, double scale = 1.0) {
            // return new WordWatermark(this._document, this, this.Header.Default, watermarkStyle, text);
            return new WordWatermark(this._document, this, watermarkStyle, textOrFilePath, horizontalOffset, verticalOffset, scale);
        }

        /// <summary>
        /// Removes all watermarks from this section including headers.
        /// </summary>
        public void RemoveWatermark() {
            foreach (var watermark in Watermarks.ToList()) {
                watermark.Remove();
            }
        }

        /// <summary>
        /// Applies border settings to the section.
        /// </summary>
        /// <param name="wordBorder">Border preset to apply.</param>
        /// <returns>The current section.</returns>
        [PowerForge.Fluent.FluentMutator]
        internal WordSection SetBorders(WordBorder wordBorder) {
            this.Borders.SetBorder(wordBorder);

            return this;
        }

        /// <summary>
        /// Inserts a horizontal line paragraph into the section.
        /// </summary>
        /// <param name="lineType">Border style of the line.</param>
        /// <param name="color">Line color.</param>
        /// <param name="size">Line width.</param>
        /// <param name="space">Line spacing.</param>
        /// <returns>The paragraph containing the line.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddHorizontalLine(WordBorderStyle? lineType = null, OfficeIMO.OfficeColor? color = null, uint size = 12, uint space = 1) {
            lineType ??= WordBorderStyle.Single;
            return this.AddParagraph("").AddHorizontalLine(lineType.Value, color, size, space);
        }

        /// <summary>
        /// Adds a hyperlink paragraph pointing to a URI.
        /// </summary>
        /// <param name="text">Display text.</param>
        /// <param name="uri">Target URI.</param>
        /// <param name="addStyle">Whether to apply hyperlink style.</param>
        /// <param name="tooltip">Optional tooltip.</param>
        /// <param name="history">Add to document history.</param>
        /// <returns>The created paragraph.</returns>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // Existing overload family renamed for 4.0; the overloads take different argument types.
        public WordHyperlink AddHyperlink(string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
#pragma warning restore RS0026, RS0027
            return this.AddParagraph("").AddHyperlink(text, uri, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds a hyperlink paragraph pointing to an internal anchor.
        /// </summary>
        /// <param name="text">Display text.</param>
        /// <param name="anchor">Bookmark anchor name.</param>
        /// <param name="addStyle">Whether to apply hyperlink style.</param>
        /// <param name="tooltip">Optional tooltip.</param>
        /// <param name="history">Add to document history.</param>
        /// <returns>The created paragraph.</returns>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // Existing overload family renamed for 4.0; the overloads take different argument types.
        public WordHyperlink AddHyperlink(string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
#pragma warning restore RS0026, RS0027
            return this.AddParagraph("").AddHyperlink(text, anchor, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds a text box paragraph to the section.
        /// </summary>
        /// <param name="text">Initial text inside the text box.</param>
        /// <param name="wrapTextImage">Wrapping style.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordImageTextWrapping wrapTextImage = WordImageTextWrapping.Square) {
            return AddParagraph(newRun: true).AddTextBox(text, wrapTextImage);
        }

        /// <summary>
        /// Adds a VML text box paragraph to the section.
        /// </summary>
        /// <param name="text">Initial text content inserted into the VML text box.</param>
        public WordTextBox AddTextBoxVml(string text) {
            return AddParagraph(newRun: true).AddTextBoxVml(text);
        }

        /// <summary>
        /// Adds an image to the section.
        /// </summary>
        /// <param name="path">Path to the image file to embed.</param>
        /// <param name="width">Optional displayed image width.</param>
        /// <param name="height">Optional displayed image height.</param>
        /// <param name="options">Image markup, wrapping and metadata options.</param>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(string path, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(path, width, height, options);
        }

        /// <summary>
        /// Adds a VML shape to the section.
        /// </summary>
        /// <param name="shapeType">Type of shape to create.</param>
        /// <param name="width">Width or line end X.</param>
        /// <param name="height">Height or line end Y.</param>
        /// <param name="fillColor">Fill color; white when omitted.</param>
        /// <param name="strokeColor">Stroke color; black when omitted.</param>
        /// <param name="strokeWeight">Stroke thickness; one point when omitted.</param>
        /// <param name="arcSize">Rounded corner size expressed as a fraction between 0 and 1.</param>
        [PowerForge.Fluent.FluentScope]
        public WordShape AddShape(WordShapeType shapeType, OfficeLength width, OfficeLength height,
            OfficeColor? fillColor = null, OfficeColor? strokeColor = null, OfficeLength? strokeWeight = null, double arcSize = 0.25) {
            return AddParagraph(newRun: true).AddShape(shapeType, width, height, fillColor, strokeColor, strokeWeight, arcSize);
        }

        /// <summary>
        /// Adds a DrawingML shape to the section.
        /// </summary>
        /// <param name="shapeType">Type of shape to create.</param>
        /// <param name="width">Width.</param>
        /// <param name="height">Height.</param>
        public WordShape AddShapeDrawing(WordShapeType shapeType, OfficeLength width, OfficeLength height) {
            return AddParagraph(newRun: true).AddShapeDrawing(shapeType, width, height);
        }

        /// <summary>
        /// Inserts a SmartArt diagram into this section.
        /// </summary>
        /// <param name="type">Layout type of the SmartArt.</param>
        /// <returns>The created <see cref="WordSmartArt"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordSmartArt AddSmartArt(WordSmartArtType type) {
            var paragraph = AddParagraph(newRun: true);
            var smartArt = new WordSmartArt(_document, paragraph, type);
            return smartArt;
        }

        /// <summary>
        /// Configures footnote properties for the section.
        /// </summary>
        /// <param name="numberingFormat">Numbering format.</param>
        /// <param name="position">Footnote position.</param>
        /// <param name="restartNumbering">Restart numbering option.</param>
        /// <param name="startNumber">Starting number.</param>
        /// <returns>The attached, editable numbering settings.</returns>
        public WordFootnoteSettings AddFootnoteProperties(WordNumberFormat? numberingFormat = null,
            WordFootnotePosition? position = null,
            WordNoteNumberRestart? restartNumbering = null,
            int? startNumber = null) {
            string? start = SectionNoteSettings.StartToken(startNumber);
            OfficeXmlNode properties = new SectionNoteSettings(this, "footnotePr").Edit();
            SectionNoteSettings.Set(properties, "pos", position?.ToOpenXmlToken());
            SectionNoteSettings.Set(properties, "numFmt", numberingFormat?.ToOpenXmlToken());
            SectionNoteSettings.Set(properties, "numStart", start);
            SectionNoteSettings.Set(properties, "numRestart", restartNumbering?.ToOpenXmlToken());

            return FootnoteSettings;
        }

        /// <summary>
        /// Configures endnote numbering for the section and placement for the whole document.
        /// </summary>
        /// <param name="numberingFormat">Numbering format.</param>
        /// <param name="position">Document-wide endnote position. A position-only update preserves section numbering.</param>
        /// <param name="restartNumbering">Restart numbering option.</param>
        /// <param name="startNumber">Starting number.</param>
        /// <returns>The attached, editable numbering settings.</returns>
        public WordEndnoteSettings AddEndnoteProperties(WordNumberFormat? numberingFormat = null,
            WordEndnotePosition? position = null,
            WordNoteNumberRestart? restartNumbering = null,
            int? startNumber = null) {
            string? start = SectionNoteSettings.StartToken(startNumber);
            OfficeXmlNode properties = new SectionNoteSettings(this, "endnotePr").Edit();
            SectionNoteSettings.Set(properties, "pos", position?.ToOpenXmlToken());
            bool positionOnly = position.HasValue && !numberingFormat.HasValue && !restartNumbering.HasValue && !startNumber.HasValue;
            if (!positionOnly) {
                SectionNoteSettings.Set(properties, "numFmt", numberingFormat?.ToOpenXmlToken());
                SectionNoteSettings.Set(properties, "numStart", start);
                SectionNoteSettings.Set(properties, "numRestart", restartNumbering?.ToOpenXmlToken());
            }
            if (position.HasValue) _document.SetDocumentEndnotePosition(position.Value);

            return EndnoteSettings;
        }

        /// <summary>
        /// Adds or updates page numbering for the section.
        /// </summary>
        /// <param name="startNumber">Starting page number.</param>
        /// <param name="format">Number format.</param>
        /// <returns>The attached, editable numbering settings.</returns>
        public WordPageNumberSettings AddPageNumbering(int? startNumber = null, WordNumberFormat? format = null) {
            string? formatToken = format?.ToOpenXmlToken();
            OfficeXmlNode section = EditSectionNode();
            OfficeXmlNode existing = FindSectionChild(section, "pgNumType");
            if (existing.Exists) existing.Remove();
            if (startNumber.HasValue || formatToken != null) {
                OfficeXmlNode numberType = AddSectionChild(section, "pgNumType");
                numberType.SetAttribute(SectionNamespace, "fmt", formatToken);
                numberType.SetAttribute(SectionNamespace, "start", OfficeXmlViewValues.Format(startNumber));
            }

            return PageNumberSettings;
        }

        /// <summary>
        /// Creates a copy of this section and inserts it after the current section.
        /// </summary>
        /// <returns>The cloned <see cref="WordSection"/>.</returns>
        public WordSection CloneSection() {
            return CloneOwnedSection();
        }

        /// <summary>
        /// Removes this section and all of its content from the document,
        /// cleaning up numbering and any unreferenced header and footer parts.
        /// </summary>
        public void RemoveSection() {
            if (TryRemovePlainOwnedSection() || TryRemoveOwnedSection()) return;
            if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            if (_document.IsOwnedReadOnly) throw new InvalidOperationException("A read-only document's sections cannot be removed.");
            throw new InvalidOperationException("The section is no longer part of the document.");
        }
    }
}
