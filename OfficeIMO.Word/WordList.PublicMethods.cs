using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Drawing;
using V = DocumentFormat.OpenXml.Vml;

namespace OfficeIMO.Word {
    // Provides public list manipulation methods.
    public partial class WordList {
        /// <summary>
        /// Adds a new empty item to the list.
        /// </summary>
        /// <param name="wordParagraph">The paragraph after which the item should be inserted. If <c>null</c> the item is appended at the default position.</param>
        /// <param name="level">The zero-based list level for the new item.</param>
        /// <returns>The newly created <see cref="WordParagraph"/> representing the list item.</returns>
        public WordParagraph AddItem(WordParagraph? wordParagraph, int level = 0) {
            return AddItem(null, level, wordParagraph);
        }

        /// <summary>
        /// Adds a new item to the list and optionally sets its text.
        /// </summary>
        /// <param name="text">Text to assign to the new list item. Pass <c>null</c> to insert an empty item.</param>
        /// <param name="level">The zero-based list level for the item.</param>
        /// <param name="wordParagraph">The paragraph after which the item is inserted. When <c>null</c> the item is appended in the default position.</param>
        /// <returns>The <see cref="WordParagraph"/> representing the created list item.</returns>
        public WordParagraph AddItem(string? text, int level = 0, WordParagraph? wordParagraph = null) {
            return AddItemCore(text, level, wordParagraph, preferSuppliedReference: false);
        }

        internal WordParagraph AddItemAfter(string? text, int level, WordParagraph wordParagraph) {
            return AddItemCore(text, level, wordParagraph, preferSuppliedReference: true);
        }

        private WordParagraph AddItemCore(string? text, int level, WordParagraph? wordParagraph, bool preferSuppliedReference) {
            var paragraph = new Paragraph();

            var levelIndex = level;
            if (_isToc || IsToc) {
                if (levelIndex < 0) levelIndex = 0;
                else if (levelIndex > 8) levelIndex = 8;
            }

            var paragraphProperties = new ParagraphProperties();
            paragraphProperties.Append(new ParagraphStyleId { Val = _document.UseBuiltInStyle("ListParagraph") });
            paragraphProperties.Append(
                new NumberingProperties(
                    new NumberingLevelReference { Val = levelIndex },
                    new NumberingId { Val = _numberId }
                ));
            paragraph.Append(paragraphProperties);

            var insertionReference = GetInsertionReference(wordParagraph, preferSuppliedReference);

            if (insertionReference is not null) {
                insertionReference.InsertAfterSelf(paragraph);
                if (_replaceInsertionAnchor &&
                    ListItems.Count == 0 &&
                    ReferenceEquals(insertionReference, _wordParagraph?._paragraph) &&
                    insertionReference is Paragraph insertionParagraph &&
                    !WordTableCell.HasMeaningfulParagraphContent(OfficeXmlNode.FromSdk(insertionParagraph))) {
                    insertionReference.Remove();
                }
            } else if (_headerFooter != null) {
                if (_headerFooter._header is not null) {
                    _headerFooter._header.Append(paragraph);
                } else if (_headerFooter._footer is not null) {
                    _headerFooter._footer.Append(paragraph);
                }
            } else if (_tableCell is not null) {
                var lastItem = ListItems.LastOrDefault();
                if (lastItem is not null) {
                    lastItem._paragraph.InsertAfterSelf(paragraph);
                } else {
                    _tableCell.Append(paragraph);
                }
            } else if (_wordParagraph is not null && _wordParagraph._paragraph.Parent is TableCell parent) {
                if (this.ListItems.Count > 0) {
                    var lastItem = this.ListItems.Last();
                    lastItem._paragraph.InsertAfterSelf(paragraph);
                } else {
                    parent.Append(paragraph);
                }
            } else if (_isToc || IsToc) {
                _document.AppendBlockToBody(paragraph);
            } else {
                _document.AppendBlockToBody(paragraph);
            }

            var newParagraph = new WordParagraph(_document, paragraph);
            newParagraph._list = this;
            _listItems.Add(newParagraph);
            if (text != null) {
                newParagraph.Text = text;
            }

            if (_isToc || IsToc) {
                newParagraph.Style = WordParagraphStyle.GetStyle(levelIndex);
            }

            return newParagraph;
        }

        /// <summary>
        /// Sets the starting number for the specified list level.
        /// Updates both the abstract definition and the list instance override.
        /// </summary>
        /// <param name="value">Starting number for the level.</param>
        /// <param name="level">Zero-based list level.</param>
        /// <example>
        /// <code><![CDATA[
        /// WordList list = document.AddCustomList();
        /// list.Numbering.AddLevel(new WordListLevel(WordListLevelKind.Decimal));
        /// list.SetStartNumberingValue(3);
        /// list.AddItem("Starts at three");
        /// ]]></code>
        /// </example>
        public void SetStartNumberingValue(int value, int level = 0) {
            ArgumentOutOfRangeException.ThrowIfNegative(level);

            var levels = Numbering.Levels;
            var targetLevel = levels.FirstOrDefault(l => l.LevelIndex == level && l.Node.HasAttribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.WordprocessingML, "ilvl"))
                ?? (levels.Count > level ? levels[level] : null);
            targetLevel?.SetStartNumberingValue(value);

            var numbering = TryGetNumberingRoot();
            if (numbering == null) {
                return;
            }

            var instance = numbering.Elements<NumberingInstance>()
                .FirstOrDefault(n => n.NumberID?.Value == _numberId);
            if (instance == null) {
                return;
            }

            var levelOverride = instance.Elements<LevelOverride>()
                .FirstOrDefault(l => l.LevelIndex?.Value == level);
            if (levelOverride == null) {
                levelOverride = new LevelOverride { LevelIndex = level };
                instance.Append(levelOverride);
            }

            var startOverride = levelOverride.GetFirstChild<StartOverrideNumberingValue>();
            if (startOverride == null) {
                startOverride = new StartOverrideNumberingValue();
                levelOverride.Append(startOverride);
            }

            startOverride.Val = value;
        }

        /// <summary>
        /// Determines the insertion reference for a new item. When an anchor paragraph is supplied, it is used only for the
        /// first insertion; subsequent items are chained after the last list item to preserve order.
        /// </summary>
        /// <param name="wordParagraph">Anchor paragraph requested for the insertion.</param>
        /// <param name="preferSuppliedReference">When <c>true</c>, use the supplied anchor even after the list already has items.</param>
        /// <returns>The <see cref="OpenXmlElement"/> that should be used as the insertion point, if any.</returns>
        private OpenXmlElement? GetInsertionReference(WordParagraph? wordParagraph, bool preferSuppliedReference) {
            var lastItem = ListItems.LastOrDefault();

            if (wordParagraph is not null) {
                if (preferSuppliedReference) {
                    return wordParagraph._paragraph;
                }
                return lastItem?._paragraph ?? wordParagraph._paragraph;
            }

            if (ListItems.Count == 0 && _wordParagraph is not null) {
                return _wordParagraph._paragraph;
            }

            return null;
        }

        internal void RemoveItem(WordParagraph paragraph) {
            _listItems.Remove(paragraph);
        }

        /// <summary>
        /// Removes the list from the document including all list items.
        /// </summary>
        /// <remarks>If no other list references the underlying numbering definition, it is deleted from the document.</remarks>
        public void Remove() {
            foreach (var listItem in _listItems.ToList()) {
                listItem.Remove();
            }
            _listItems.Clear();

            var numberingPart = _document._wordprocessingDocument?.MainDocumentPart?.NumberingDefinitionsPart;
            var numbering = numberingPart?.Numbering;
            if (numbering != null) {
                bool stillReferenced = _document.EnumerateAllParagraphs()
                    .Any(p => p.IsListItem && p._listNumberId == _numberId);

                if (!stillReferenced) {
                    var abstractNum = numbering.Elements<AbstractNum>().FirstOrDefault(a => a.AbstractNumberId?.Value == _abstractId);
                    abstractNum?.Remove();

                    var numberingInstance = numbering.Elements<NumberingInstance>().FirstOrDefault(n => n.NumberID?.Value == _numberId);
                    numberingInstance?.Remove();

                    if (!numbering.Elements<AbstractNum>().Any() &&
                        !numbering.Elements<NumberingInstance>().Any() &&
                        !numbering.Elements<NumberingPictureBullet>().Any()) {
                        if (numberingPart != null) {
                            _document._wordprocessingDocument!.MainDocumentPart!.DeletePart(numberingPart);
                        }
                    }
                }
            }
        }

        /// <summary>
        /// Creates a copy of this list after the last item.
        /// </summary>
        /// <returns>The newly created <see cref="WordList"/>.</returns>
        /// <exception cref="InvalidOperationException">Thrown when the list contains no items.</exception>
        public WordList Clone() {
            var reference = ListItems.LastOrDefault()?._paragraph;
            if (reference == null) {
                throw new InvalidOperationException("Cannot clone an empty list.");
            }
            return Clone(reference, true);
        }

        /// <summary>
        /// Clones this list and inserts it relative to the provided paragraph.
        /// </summary>
        /// <param name="paragraph">The reference paragraph used for insertion.</param>
        /// <param name="after">If set to <c>true</c> the clone is inserted after the reference paragraph; otherwise it is inserted before.</param>
        /// <returns>The cloned <see cref="WordList"/>.</returns>
        public WordList Clone(WordParagraph paragraph, bool after = true) {
            return Clone(paragraph._paragraph, after);
        }

        /// <summary>
        /// Merges another list into this list.
        /// </summary>
        /// <param name="documentList">The list whose items should be moved into this instance.</param>
        /// <remarks>The source list is removed after its items are transferred.</remarks>
        public void Merge(WordList documentList) {
            foreach (var item in documentList.ListItems.ToList()) {
                var numberingProperties = item._paragraphProperties?.NumberingProperties;
                if (numberingProperties != null && numberingProperties.NumberingId != null) {
                    numberingProperties.NumberingId.Val = this._numberId;
                }
                documentList._listItems.Remove(item);
                item._list = this;
                _listItems.Add(item);
            }
            documentList.Remove();
        }

        /// <summary>
        /// Creates a bulleted list using a custom symbol and formatting.
        /// </summary>
        /// <param name="document">The parent document.</param>
        /// <param name="symbol">The character to use as the bullet symbol.</param>
        /// <param name="fontFamily">Font family used for the bullet symbol.</param>
        /// <param name="color">Optional color for the symbol.</param>
        /// <param name="fontSize">Optional font size for the symbol.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public static WordList AddCustomBulletList(WordDocument document, char symbol, string fontFamily, OfficeIMO.OfficeColor? color, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            ArgumentNullException.ThrowIfNull(document);

            var list = document.AddList(WordListStyle.Custom);

            var level = new Level();
            level.Append(new StartNumberingValue() { Val = 1 });
            level.Append(new NumberingFormat() { Val = NumberFormatValues.Bullet });
            level.Append(new LevelText() { Val = symbol.ToString() });
            level.Append(new LevelJustification() { Val = LevelJustificationValues.Left });

            var prevProps = new PreviousParagraphProperties();
            prevProps.Append(new Indentation() { Left = "720", Hanging = "360" });
            level.Append(prevProps);

            var symbolProps = new NumberingSymbolRunProperties();
            if (!string.IsNullOrEmpty(fontFamily)) {
                symbolProps.Append(new RunFonts { Ascii = fontFamily, HighAnsi = fontFamily });
            }
            if (color.HasValue) {
                symbolProps.Append(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = color.Value.ToRgbHex() });
            }
            if (fontSize.HasValue) {
                var size = checked((int)fontSize.Value.ToHalfPoints()).ToString(System.Globalization.CultureInfo.InvariantCulture);
                symbolProps.Append(new FontSize { Val = size });
                symbolProps.Append(new FontSizeComplexScript { Val = size });
            }
            level.Append(symbolProps);

            list.Numbering.AddLevel(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(level));

            return list;
        }

        /// <summary>
        /// Creates a custom bulleted list using a predefined <see cref="WordBulletSymbol"/>.
        /// </summary>
        /// <param name="document">The parent document.</param>
        /// <param name="symbol">Predefined bullet symbol to use.</param>
        /// <param name="fontFamily">Font family used for the symbol.</param>
        /// <param name="color">Optional <see cref="OfficeIMO.OfficeColor"/> for the symbol.</param>
        /// <param name="fontSize">Optional font size in points.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public static WordList AddCustomBulletList(WordDocument document, WordBulletSymbol symbol, string fontFamily, OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            return AddCustomBulletList(document, (char)symbol, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Creates a bulleted list using one of the predefined <see cref="WordListLevelKind"/> values.
        /// </summary>
        /// <param name="document">The parent document.</param>
        /// <param name="kind">Determines which bullet symbol to use.</param>
        /// <param name="fontFamily">Font family used for the symbol.</param>
        /// <param name="color">Optional symbol color.</param>
        /// <param name="fontSize">Optional font size in points.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public static WordList AddCustomBulletList(WordDocument document, WordListLevelKind kind, string fontFamily, OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            char symbol = GetBulletSymbol(kind);
            return AddCustomBulletList(document, symbol, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Creates a list that does not contain any predefined levels. Levels can
        /// be configured manually after creation.
        /// </summary>
        /// <param name="document">Parent document where the list will be added.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public static WordList AddCustomList(WordDocument document) {
            ArgumentNullException.ThrowIfNull(document);

            var list = document.AddList(WordListStyle.Custom);
            list.Numbering.RemoveAllLevels();
            return list;
        }

        /// <summary>
        /// Creates a custom bullet list using an image as the bullet symbol.
        /// </summary>
        /// <param name="document">Parent document where the list will be added.</param>
        /// <param name="imageStream">Stream containing the image data.</param>
        /// <param name="fileName">File name used to determine the image type.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public static WordList AddPictureBulletList(WordDocument document, Stream imageStream, string fileName) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(imageStream);

            var numberingPart = document._wordprocessingDocument?.MainDocumentPart?.NumberingDefinitionsPart;
            if (numberingPart == null) {
                numberingPart = document.MainDocumentPartRoot.AddNewPart<NumberingDefinitionsPart>();
                numberingPart.Numbering = new Numbering();
            }
            var numbering = numberingPart.Numbering ??= new Numbering();
            EnsureW15Namespace(numbering);

            string relId = Helpers.UseSeekableImageStream(imageStream, preparedImageStream => {
                var characteristics = Helpers.GetImageCharacteristics(preparedImageStream, fileName);
                var imagePart = numberingPart.AddImagePart(OfficeImageInfo.GetMimeType(characteristics.Type));
                preparedImageStream.Position = 0;
                imagePart.FeedData(preparedImageStream);
                return numberingPart.GetIdOfPart(imagePart);
            });

            int picId = numbering.Elements<NumberingPictureBullet>()
                .Select(p => (int)(p.NumberingPictureBulletId?.Value ?? 0))
                .DefaultIfEmpty(0)
                .Max() + 1;

            var numPicBullet = new NumberingPictureBullet { NumberingPictureBulletId = picId };
            var pict = new PictureBulletBase();
            var shape = new V.Shape { Style = "width:12pt;height:12pt" };
            var imageData = new V.ImageData { RelationshipId = relId };
            shape.Append(imageData);
            pict.Append(shape);
            numPicBullet.Append(pict);
            numbering.Append(numPicBullet);

            var list = document.AddList(WordListStyle.Custom);
            list.Numbering.RemoveAllLevels();
            AbstractNum pictureDefinition = NewDefinition(WordListStyles.PictureBulletMarkup, list._abstractId);
            pictureDefinition.Descendants<LevelPictureBulletId>().First().Val = picId;
            list.ReplaceAbstractNum(pictureDefinition);
            return list;
        }

        /// <summary>
        /// Creates a custom bullet list using an image file as the bullet symbol.
        /// </summary>
        /// <param name="document">Parent document where the list will be added.</param>
        /// <param name="imagePath">Path to the image file.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public static WordList AddPictureBulletList(WordDocument document, string imagePath) {
            using var stream = new FileStream(imagePath, FileMode.Open, FileAccess.Read, FileShare.Read);
            return AddPictureBulletList(document, stream, System.IO.Path.GetFileName(imagePath));
        }

        /// <summary>
        /// Adds a new bullet list level using a custom symbol character.
        /// </summary>
        /// <param name="levelIndex">Index of the level starting from 1.</param>
        /// <param name="symbol">Character used for the bullet.</param>
        /// <param name="fontFamily">Font family used for the symbol.</param>
        /// <param name="color">Bullet color.</param>
        /// <param name="fontSize">Optional font size.</param>
        /// <returns>The newly attached <see cref="WordListLevel"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public WordListLevel AddListLevel(int levelIndex, char symbol, string fontFamily, OfficeIMO.OfficeColor? color, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            ArgumentOutOfRangeException.ThrowIfLessThan(levelIndex, 1);

            var currentCount = this.Numbering.Levels.Count;
            if (currentCount > 0 && levelIndex > currentCount + 1) {
                var last = this.Numbering.Levels.Last().Node;
                while (this.Numbering.Levels.Count < levelIndex - 1) {
                    this.Numbering.AddLevel(last.Clone());
                }
            }

            if (currentCount == 0 && levelIndex > 1) {
                var placeholder = CreateBulletLevel(symbol, fontFamily, color, fontSize);
                while (this.Numbering.Levels.Count < levelIndex - 1) {
                    var clone = (Level)placeholder.CloneNode(true);
                    this.Numbering.AddLevel(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(clone));
                }
            }

            var newLevel = CreateBulletLevel(symbol, fontFamily, color, fontSize);
            return new WordListLevel(this.Numbering.AddLevel(OfficeIMO.OpenXml.Internal.OfficeXmlNode.FromSdk(newLevel)));
        }

        /// <summary>
        /// Adds a new bullet list level using a predefined <see cref="WordBulletSymbol"/>.
        /// </summary>
        /// <param name="levelIndex">Index of the level starting from 1.</param>
        /// <param name="symbol">Predefined bullet symbol.</param>
        /// <param name="fontFamily">Font family used for the symbol.</param>
        /// <param name="color">Optional symbol color.</param>
        /// <param name="fontSize">Optional font size in points.</param>
        /// <returns>The newly attached <see cref="WordListLevel"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public WordListLevel AddListLevel(int levelIndex, WordBulletSymbol symbol, string fontFamily, OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            return AddListLevel(levelIndex, (char)symbol, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Adds a new bullet list level using one of the predefined <see cref="WordListLevelKind"/> values.
        /// </summary>
        /// <param name="levelIndex">Index of the level starting from 1.</param>
        /// <param name="kind">Determines which bullet symbol to use.</param>
        /// <param name="fontFamily">Font family used for the symbol.</param>
        /// <param name="color">Optional symbol color.</param>
        /// <param name="fontSize">Optional font size in points.</param>
        /// <returns>The newly attached <see cref="WordListLevel"/>.</returns>
        /// <example>
        /// <code><![CDATA[
        /// WordList list = document.AddCustomList();
        /// list.AddListLevel(1, WordListLevelKind.BulletSquareSymbol, "Courier New", color: OfficeIMO.OfficeColor.Parse("#FF0000"), fontSize: global::OfficeIMO.OfficeLength.Points(14));
        /// list.AddListLevel(2, WordListLevelKind.BulletBlackCircle, "Arial", color: OfficeIMO.OfficeColor.Parse("#00FF00"), fontSize: global::OfficeIMO.OfficeLength.Points(10));
        ///
        /// list.AddItem("Top level");
        /// list.AddItem("Nested level", 1);
        /// ]]></code>
        /// </example>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public WordListLevel AddListLevel(int levelIndex, WordListLevelKind kind, string fontFamily, OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            char symbol = GetBulletSymbol(kind);
            return AddListLevel(levelIndex, symbol, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Converts this list to a numbered style while preserving existing list items.
        /// </summary>
        public void ConvertToNumbered() {
            ReplaceAbstractNum(NewDefinition(WordListStyles.GetDefinitionMarkup(WordListStyle.Numbered), _abstractId));
        }

        /// <summary>
        /// Converts this list to a bulleted style while preserving existing list items.
        /// </summary>
        public void ConvertToBulleted() {
            ReplaceAbstractNum(NewDefinition(WordListStyles.GetDefinitionMarkup(WordListStyle.Bulleted), _abstractId));
        }
    }
}
