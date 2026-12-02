using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word {
    // Adds public operations for working with sections.
    public partial class WordSection {
        internal static WordSection AddSdkSection(WordDocument document, WordSectionBreakType breakType) {
            var paragraph = new Paragraph();
            ParagraphProperties paragraphProperties = paragraph.ParagraphProperties ??= new ParagraphProperties();

            SectionProperties sectionProperties = WordHeadersAndFooters.CreateSectionProperties();

            paragraphProperties.AddChild(sectionProperties, true);
            document.AppendBlockToBody(paragraph);

            WordSection wordSection = new WordSection(document, paragraph);
            // Section properties describe how their own section starts, not the following one.
            // Let the constructor preserve the preceding section before setting the new start.
            wordSection.BreakType = breakType;
            PageNumberType? pageNumberType = wordSection._sectionProperties.GetFirstChild<PageNumberType>();
            if (pageNumberType != null) pageNumberType.Start = null;

            return wordSection;
        }

        /// <summary>
        /// Adds a new paragraph to the section.
        /// </summary>
        /// <param name="newRun">Whether to create a run within the paragraph.</param>
        /// <returns>The created paragraph.</returns>
        public WordParagraph AddParagraph(bool newRun) {
            if (AddOwnedSectionParagraph(newRun) is { } owned) return owned;
            var wordParagraph = new WordParagraph(_document, newParagraph: true, newRun: newRun);
            AppendParagraphToSection(wordParagraph);
            return wordParagraph;
        }

        /// <summary>
        /// Adds a new paragraph containing the specified text.
        /// </summary>
        /// <param name="text">Text to place in the paragraph.</param>
        /// <returns>The created paragraph.</returns>
        public WordParagraph AddParagraph(string text = "") {
            if (AddOwnedSectionParagraph(newRun: false) is { } owned) {
                if (!string.IsNullOrEmpty(text)) owned.Text = text;
                return owned;
            }
            WordParagraph paragraph = new WordParagraph(_document, newParagraph: true, newRun: false);
            if (!string.IsNullOrEmpty(text)) {
                paragraph.Text = text;
            }

            AppendParagraphToSection(paragraph);
            return paragraph;
        }

        /// <summary>
        /// Appends the provided paragraph to the end of this section in the document body.
        /// </summary>
        /// <param name="wordParagraph">Paragraph to append.</param>
        internal void AppendParagraphToSection(WordParagraph wordParagraph) {
            ArgumentNullException.ThrowIfNull(wordParagraph);

            if (wordParagraph._paragraph == null) {
                throw new InvalidOperationException("Paragraph does not contain an OpenXml representation.");
            }

            if (wordParagraph._paragraph.Parent != null) {
                wordParagraph._paragraph.Remove();
            }
            wordParagraph._document = _document;
            AppendElementToSection(wordParagraph._paragraph);
            wordParagraph.Parent = this;
        }

        private void AppendElementToSection(OpenXmlElement element) {
            var body = _document._wordprocessingDocument?.MainDocumentPart?.Document?.Body
                ?? throw new InvalidOperationException("Document body is missing.");

            var insertBefore = GetInsertionBoundaryElement();
            if (insertBefore != null && insertBefore.Parent == body) {
                _document.InsertBodyBlockBefore(body, element, insertBefore);
                return;
            }

            if (_sectionProperties.Parent == body) {
                _document.InsertBodyBlockBefore(body, element, _sectionProperties);
                return;
            }

            body.Append(element);
        }

        private OpenXmlElement? GetInsertionBoundaryElement() {
            var sections = _document.Sections;
            var currentIndex = sections.IndexOf(this);
            if (currentIndex < 0) {
                return GetSectionBoundaryElement() ?? GetFinalSectionBoundaryElement();
            }

            if (currentIndex == sections.Count - 1) {
                return GetFinalSectionBoundaryElement() ?? GetSectionBoundaryElement();
            }

            return GetSectionBoundaryElement() ?? GetNextSectionBoundaryElement(currentIndex);
        }

        private OpenXmlElement? GetNextSectionBoundaryElement(int currentIndex) {
            var sections = _document.Sections;
            if (currentIndex < 0) {
                return null;
            }

            for (int i = currentIndex + 1; i < sections.Count; i++) {
                var boundary = sections[i].GetSectionBoundaryElement();
                if (boundary != null) {
                    return boundary;
                }
            }

            return null;
        }

        private OpenXmlElement? GetFinalSectionBoundaryElement() {
            return _document.GetBodyInsertionBoundary()
                ?? (_sectionProperties.Parent is Body ? _sectionProperties : null);
        }

        private OpenXmlElement? GetSectionBoundaryElement() {
            if (_sectionProperties.Parent is Body) {
                return _sectionProperties;
            }

            if (_sectionProperties.Parent is ParagraphProperties paragraphProperties
                && paragraphProperties.Parent is Paragraph paragraph
                && paragraph.Parent is Body) {
                return paragraph;
            }

            if (_paragraph != null && _paragraph.Parent is Body) {
                return _paragraph;
            }

            return null;
        }

        /// <summary>
        /// Adds a table to the section.
        /// </summary>
        /// <param name="rows">Number of rows.</param>
        /// <param name="columns">Number of columns.</param>
        /// <param name="tableStyle">Table style to apply.</param>
        public WordTable AddTable(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            if (_document._ownedModel is { } model && !_ownedSectionNode.IsNone) {
                WordOwnedEdits.PrepareBodyEdit(model);
                OfficeXmlNode body = new OfficeXmlNode(model.Document, model.Body);
                OfficeXmlNode boundary = FindOwnedBodyBoundary(body);
                if (boundary.Exists) {
                    if (boundary.Is(SectionNamespace, "sectPr")) PlaceFinalSection(body, boundary);
                    return WordTable.InsertAuthoredTable(_document, body, boundary, rows, columns, tableStyle);
                }
            }

            var table = WordTable.Create(_document, rows, columns, tableStyle);
            AppendElementToSection(table._table);
            return table;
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
        public WordSection SetBorders(WordBorder wordBorder) {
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
        public WordHyperLink AddHyperLink(string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
            return this.AddParagraph("").AddHyperLink(text, uri, addStyle, tooltip, history);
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
        public WordHyperLink AddHyperLink(string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
            return this.AddParagraph("").AddHyperLink(text, anchor, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds a text box paragraph to the section.
        /// </summary>
        /// <param name="text">Initial text inside the text box.</param>
        /// <param name="wrapTextImage">Wrapping style.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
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
            if (CloneOwnedSection() is { } owned) return owned;
            var body = _document._wordprocessingDocument!.MainDocumentPart!.Document!.Body!;
            OpenXmlElement sectionEnd;
            if (_sectionProperties.Parent is ParagraphProperties pPr && pPr.Parent is Paragraph para) {
                sectionEnd = para;
            } else {
                sectionEnd = _sectionProperties;
            }
            var bodyElements = body.ChildElements.ToList();
            int endIndex = bodyElements.IndexOf(sectionEnd);
            int startIndex = endIndex;

            while (startIndex > 0) {
                var previous = bodyElements[startIndex - 1];
                if (previous is Paragraph p && p.ParagraphProperties?.SectionProperties != null) {
                    break;
                }
                if (previous is SectionProperties) {
                    break;
                }
                startIndex--;
            }

            OpenXmlElement reference = sectionEnd;
            for (int i = startIndex; i < endIndex; i++) {
                var clone = bodyElements[i].CloneNode(true);
                WordTable.CopyGridNormalizationState(OfficeXmlNode.FromSdk(bodyElements[i]), OfficeXmlNode.FromSdk(clone));
                reference = reference.InsertAfterSelf(clone);
            }

            WordSection newSection;
            if (sectionEnd is Paragraph paragraph) {
                var clonedParagraph = (Paragraph)paragraph.CloneNode(true);
                WordTable.CopyGridNormalizationState(OfficeXmlNode.FromSdk(paragraph), OfficeXmlNode.FromSdk(clonedParagraph));
                reference = reference.InsertAfterSelf(clonedParagraph);
                var sectPr = clonedParagraph.ParagraphProperties?.SectionProperties;
                newSection = new WordSection(_document, sectPr, clonedParagraph);
            } else {
                var clonedSectionProperties = (SectionProperties)_sectionProperties.CloneNode(true);
                reference = reference.InsertAfterSelf(clonedSectionProperties);
                newSection = new WordSection(_document, clonedSectionProperties, null);
            }

            int index = _document.Sections.IndexOf(this);
            _document.Sections.Remove(newSection);
            _document.Sections.Insert(index + 1, newSection);

            return newSection;
        }

        /// <summary>
        /// Removes this section and all of its content from the document,
        /// cleaning up numbering and any unreferenced header and footer parts.
        /// </summary>
        public void RemoveSection() {
            if (TryRemovePlainOwnedSection() || TryRemoveOwnedSection()) return;
            HashSet<int> numberingIds = CollectReferencedNumberingIds();

            foreach (var element in this.ElementsByType.ToList()) {
                switch (element) {
                    case WordParagraph paragraph:
                        paragraph.Remove();
                        break;
                    case WordTable table:
                        table.Remove();
                        break;
                    case WordTextBox textBox:
                        textBox.Remove();
                        break;
                    case WordImage image:
                        image.Remove();
                        break;
                    case WordEmbeddedDocument embedded:
                        embedded.Remove();
                        break;
                }
            }

            foreach (var headerRef in _sectionProperties.Elements<HeaderReference>().ToList()) {
                var id = headerRef.Id?.Value;
                if (id != null) {
                    bool usedElsewhere = _document.Sections
                        .Where(s => s != this)
                        .Any(s => s._sectionProperties.Elements<HeaderReference>().Any(hr => hr.Id == id));
                    if (!usedElsewhere) {
                        var mainDocumentPart = _document._wordprocessingDocument?.MainDocumentPart;
                        var part = mainDocumentPart?.Parts
                            .FirstOrDefault(candidate => candidate.RelationshipId == id)
                            .OpenXmlPart as HeaderPart;
                        if (part != null) {
                            mainDocumentPart!.DeletePart(part);
                        }
                    }
                }
                headerRef.Remove();
            }

            foreach (var footerRef in _sectionProperties.Elements<FooterReference>().ToList()) {
                var id = footerRef.Id?.Value;
                if (id != null) {
                    bool usedElsewhere = _document.Sections
                        .Where(s => s != this)
                        .Any(s => s._sectionProperties.Elements<FooterReference>().Any(fr => fr.Id == id));
                    if (!usedElsewhere) {
                        var mainDocumentPart = _document._wordprocessingDocument?.MainDocumentPart;
                        var part = mainDocumentPart?.Parts
                            .FirstOrDefault(candidate => candidate.RelationshipId == id)
                            .OpenXmlPart as FooterPart;
                        if (part != null) {
                            mainDocumentPart!.DeletePart(part);
                        }
                    }
                }
                footerRef.Remove();
            }

            if (_sectionProperties.Parent is Paragraph p) {
                p.Remove();
            } else if (_sectionProperties.Parent != null) {
                _sectionProperties.Remove();
            }

            _document.Sections.Remove(this);
            RemoveOrphanedNumbering(numberingIds);
        }

        private void RemoveOrphanedNumbering(IEnumerable<int> numberingIds) {
            NumberingDefinitionsPart? numberingPart =
                _document._wordprocessingDocument?.MainDocumentPart?.NumberingDefinitionsPart;
            Numbering? numbering = numberingPart?.Numbering;
            if (numbering == null) {
                return;
            }

            HashSet<int> referencedIds = CollectReferencedNumberingIds();

            foreach (int numberingId in numberingIds.Where(id => !referencedIds.Contains(id))) {
                NumberingInstance? instance = numbering.Elements<NumberingInstance>()
                    .FirstOrDefault(candidate => candidate.NumberID?.Value == numberingId);
                int? abstractId = instance?.AbstractNumId?.Val?.Value;
                instance?.Remove();

                if (abstractId.HasValue &&
                    !numbering.Elements<NumberingInstance>()
                        .Any(candidate => candidate.AbstractNumId?.Val?.Value == abstractId.Value)) {
                    numbering.Elements<AbstractNum>()
                        .FirstOrDefault(candidate => candidate.AbstractNumberId?.Value == abstractId.Value)
                        ?.Remove();
                }
            }

            if (!numbering.Elements<AbstractNum>().Any() &&
                !numbering.Elements<NumberingInstance>().Any() &&
                !numbering.Elements<NumberingPictureBullet>().Any() &&
                numberingPart != null) {
                _document._wordprocessingDocument!.MainDocumentPart!.DeletePart(numberingPart);
            }
        }

        private HashSet<int> CollectReferencedNumberingIds() {
            var numberingIds = new HashSet<int>();
            MainDocumentPart? mainPart = _document._wordprocessingDocument?.MainDocumentPart;
            if (mainPart == null) {
                return numberingIds;
            }

            var visited = new HashSet<OpenXmlPart>();
            void Visit(OpenXmlPart part) {
                if (!visited.Add(part)) {
                    return;
                }

                OpenXmlPartRootElement? root = part.RootElement;
                if (root != null) {
                    foreach (NumberingId numberingId in root.Descendants<NumberingId>()) {
                        if (numberingId.Val?.Value is int value) {
                            numberingIds.Add(value);
                        }
                    }
                }

                foreach (IdPartPair child in part.Parts) {
                    Visit(child.OpenXmlPart);
                }
            }

            Visit(mainPart);
            return numberingIds;
        }
    }
}
