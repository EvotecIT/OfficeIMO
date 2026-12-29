#pragma warning disable RS0026 // Each AddImage overload takes a different required image source, so calls stay unambiguous.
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
        /// Adds a watermark to every page of the section. As in Word, it goes into the section's page headers.
        /// </summary>
        /// <remarks>
        /// <para>The first-page and even-page headers get it too when <see cref="WordPageSetup.DifferentFirstPage"/> or
        /// <see cref="WordPageSetup.DifferentOddAndEvenPages"/> is on, so turn these on first. Changes to the returned
        /// watermark apply to all of them.</para>
        /// <para>A section that showed the previous section's header gets its own copy of it, with this watermark in place of
        /// the inherited one. The section after this one keeps the header it showed until now. Sections added later show
        /// this section's header, and with it the watermark, until they have their own.</para>
        /// </remarks>
        /// <param name="options">Text or image source, size, position, rotation, opacity, colour and font.</param>
        /// <returns>The created <see cref="WordWatermark"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordWatermark AddWatermark(WordWatermarkOptions options) {
            WordWatermark.Validate(options);
            // A picture that can't be read must not leave the section with other headers than it had.
            byte[]? image = WordWatermark.ReadImage(options);
            var types = new List<OfficeHeaderFooterKind> { OfficeHeaderFooterKind.Default };
            if (PageSetup.DifferentFirstPage) types.Insert(0, OfficeHeaderFooterKind.First);
            if (DocumentOddEvenSettingEnabled) types.Insert(types.Count - 1, OfficeHeaderFooterKind.Even);
            // Read before the first header is separated, after which another type of page may no longer share its header.
            bool[] fromOtherSection = types.Select(type => IsLinkedToPrevious(header: true, type) || SharesStoryWithAnotherSection(header: true, type)).ToArray();
            var copies = new List<WordWatermark>();
            for (int index = 0; index < types.Count - 1; index++) {
                copies.Add(new WordWatermark(_document, HeaderForWatermark(types[index], fromOtherSection[index]), options, image: image));
            }
            return new WordWatermark(_document, HeaderForWatermark(OfficeHeaderFooterKind.Default, fromOtherSection[types.Count - 1]), options, copies, image);
        }

        /// <summary>
        /// The section's own header of a type, which no other section shows, without the watermarks of a header it showed
        /// together with another section.
        /// </summary>
        private WordHeader HeaderForWatermark(OfficeHeaderFooterKind type, bool fromOtherSection) {
            IReadOnlyList<WordSection> sections = _document.Sections;
            for (int index = GetSectionOrdinal() + 1; index < sections.Count && sections[index].IsLinkedToPrevious(header: true, type); index++) {
                // A section without a first page of its own doesn't show that header, but passes it on to the next one.
                if (type == OfficeHeaderFooterKind.First && !sections[index].PageSetup.DifferentFirstPage) continue;
                sections[index].SetLinkedToPrevious(header: true, type, linked: false);
                break;
            }
            if (IsLinkedToPrevious(header: true, type)) SetLinkedToPrevious(header: true, type, linked: false);
            else if (!SeparateSharedStory(header: true, type)) TryAddOwnedStory(header: true, RunningStoryTypeToken(type));
            WordHeader header = PageSetup.GetHeader(type) ?? throw new InvalidOperationException("The section's header is missing.");
            if (fromOtherSection) {
                // The list also has controls that start with another picture, such as a logo, which belong to the header.
                foreach (WordWatermark watermark in header.Watermarks.Where(item => WordWatermark.IsBuildingBlock(item.BlockNode)).ToList()) watermark.Remove();
                foreach (WordWatermark watermark in WordWatermark.FromPictures(_document, header.StoryRoot).ToList()) watermark.Remove();
            }
            return header;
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
        /// Adds a hyperlink to an external address in a new paragraph.
        /// </summary>
        /// <param name="text">Display text for the hyperlink.</param>
        /// <param name="uri">Target address. Use <c>AddBookmarkLink</c> to link to a bookmark in the document.</param>
        /// <param name="options">Optional style, tooltip and history settings.</param>
        /// <returns>The created <see cref="WordHyperlink"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordHyperlink AddHyperlink(string text, Uri uri, WordHyperlinkOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(text);
            ArgumentNullException.ThrowIfNull(uri);
            return this.AddParagraph("").AddHyperlink(text, uri, options);
        }

        /// <summary>
        /// Adds a link to a bookmark in the document in a new paragraph.
        /// </summary>
        /// <param name="text">Display text for the link.</param>
        /// <param name="bookmarkName">Name of the target bookmark.</param>
        /// <param name="options">Optional style, tooltip and history settings.</param>
        /// <returns>The created <see cref="WordHyperlink"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordHyperlink AddBookmarkLink(string text, string bookmarkName, WordHyperlinkOptions? options = null) {
            ArgumentException.ThrowIfNullOrWhiteSpace(text);
            ArgumentException.ThrowIfNullOrWhiteSpace(bookmarkName);
            return this.AddParagraph("").AddBookmarkLink(text, bookmarkName, options);
        }

        /// <summary>
        /// Adds a text box in a new paragraph of the section.
        /// </summary>
        /// <param name="text">Initial text inside the text box.</param>
        /// <param name="options">Wrapping and VML settings. A DrawingML text box with square wrapping is added by default.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordTextBoxOptions? options = null) {
            return AddParagraph(newRun: true).AddTextBox(text, options);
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
        /// Adds an image stream to the section without disposing the caller's stream.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(Stream stream, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(stream, width, height, options);
        }

        /// <summary>
        /// Adds image bytes to the section.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordImage AddImage(byte[] imageBytes, OfficeLength? width = null, OfficeLength? height = null, WordImageOptions? options = null) {
            return AddParagraph(newRun: true).AddImage(imageBytes, width, height, options);
        }

        /// <summary>
        /// Adds a preset shape in a new paragraph of the section.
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

        /// <summary>
        /// Inserts a SmartArt diagram in a new paragraph.
        /// </summary>
        /// <param name="kind">Diagram layout. Word supports <see cref="OfficeDiagramKind.Process"/>, <see cref="OfficeDiagramKind.Hierarchy"/>,
        /// <see cref="OfficeDiagramKind.Cycle"/>, <see cref="OfficeDiagramKind.PictureOrgChart"/> and <see cref="OfficeDiagramKind.ContinuousBlockProcess"/>.</param>
        /// <returns>The created <see cref="WordSmartArt"/>.</returns>
        /// <exception cref="NotSupportedException">The layout has no Word SmartArt template.</exception>
        [PowerForge.Fluent.FluentScope]
        public WordSmartArt AddSmartArt(OfficeDiagramKind kind) => AddSmartArt(WordSmartArt.LayoutFor(kind));

        internal WordSmartArt AddSmartArt(WordSmartArtType type) {
            return new WordSmartArt(_document, AddParagraph(newRun: true), type);
        }

        /// <summary>
        /// Configures footnote properties for the section.
        /// </summary>
        /// <param name="numberingFormat">Numbering format.</param>
        /// <param name="position">Footnote position.</param>
        /// <param name="restartNumbering">Restart numbering option.</param>
        /// <param name="startNumber">Starting number.</param>
        /// <returns>The attached, editable numbering settings.</returns>
        internal WordFootnoteSettings AddFootnoteProperties(WordNumberFormat? numberingFormat = null,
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
        internal WordEndnoteSettings AddEndnoteProperties(WordNumberFormat? numberingFormat = null,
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
        /// <returns>The new <see cref="WordSection"/>.</returns>
        public WordSection Duplicate() {
            return CloneOwnedSection();
        }

        /// <summary>
        /// Removes this section and all of its content from the document,
        /// cleaning up numbering and any unreferenced header and footer parts.
        /// </summary>
        public void Remove() {
            if (TryRemovePlainOwnedSection() || TryRemoveOwnedSection()) return;
            if (_document.IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            if (_document.IsOwnedReadOnly) throw new InvalidOperationException("A read-only document's sections cannot be removed.");
            throw new InvalidOperationException("The section is no longer part of the document.");
        }
    }
}
