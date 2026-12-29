using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    // Provides public list manipulation methods.
    public partial class WordList {
        /// <summary>
        /// Adds a new item to the list and optionally sets its text.
        /// </summary>
        /// <param name="text">Text to assign to the new list item. Pass <c>null</c> to insert an empty item.</param>
        /// <param name="level">The zero-based list level for the item.</param>
        /// <param name="wordParagraph">Anchor for the first item. Later anchored additions follow the last list item. When <c>null</c> the item is appended in the default position.</param>
        /// <returns>The <see cref="WordParagraph"/> representing the created list item.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddItem(string? text = null, int level = 0, WordParagraph? wordParagraph = null) {
            return AddItemCore(text, level, wordParagraph, preferSuppliedReference: false);
        }

        internal WordParagraph AddItemAfter(string? text, int level, WordParagraph wordParagraph) {
            return AddItemCore(text, level, wordParagraph, preferSuppliedReference: true);
        }

        private WordParagraph AddItemCore(string? text, int level, WordParagraph? wordParagraph, bool preferSuppliedReference) {
            bool isHeadingList = _isToc || HasHeadingItem();
            int levelIndex = isHeadingList ? Math.Max(0, Math.Min(level, 8)) : level;

            string styleId = GetListParagraphStyleId();

            OfficeXmlNode reference = GetInsertionReference(wordParagraph, preferSuppliedReference);
            OfficeXmlNode parent;
            OfficeXmlNode before;
            if (!reference.IsNone) {
                parent = reference.Parent;
                before = reference.NextSibling;
            } else if (_headerFooter != null) {
                parent = _headerFooter.StoryRoot;
                if (parent.Tree is { } headerTree) _headerFooter.TrackOwnedParagraphs(headerTree);
                before = TerminalExtension(parent);
            } else if (!TableCell.IsNone || _wordParagraph?.ParagraphNode.Parent.Is(WList, "tc") == true) {
                OfficeXmlNode lastItem = ListItems.LastOrDefault()?.ParagraphNode ?? default;
                parent = !lastItem.IsNone ? lastItem.Parent : !TableCell.IsNone ? TableCell : _wordParagraph!.ParagraphNode.Parent;
                before = lastItem.IsNone ? TerminalExtension(parent) : lastItem.NextSibling;
            } else {
                if (_document._ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
                parent = WordPackageView.For(_document).Main?.RootNamed(WList, "document").Child(WList, "body") ?? default;
                if (parent.IsNone) throw new InvalidOperationException("The document does not contain a body.");
                OfficeXmlNode extension = TerminalExtension(parent);
                OfficeXmlNode finalSection = parent.LastChild(WList, "sectPr");
                if (!finalSection.IsNone && finalSection.NextSibling != extension) {
                    finalSection.Remove();
                    finalSection = parent.InsertBefore(finalSection, extension);
                }
                before = finalSection.IsNone ? extension : finalSection;
            }

            OfficeXmlNode paragraph = parent.CreateElement(WList, "p");
            OfficeXmlNode properties = AppendNumberingElement(paragraph, "pPr");
            AppendNumberingElement(properties, "pStyle").SetAttribute(WList, "val", styleId);
            OfficeXmlNode numbering = AppendNumberingElement(properties, "numPr");
            AppendNumberingElement(numbering, "ilvl").SetAttribute(WList, "val", levelIndex.ToString(CultureInfo.InvariantCulture));
            AppendNumberingElement(numbering, "numId").SetAttribute(WList, "val", _numberId.ToString(CultureInfo.InvariantCulture));
            paragraph = parent.InsertBefore(paragraph, before);
            if (_replaceInsertionAnchor && _listItems.Count == 0 && !reference.IsNone &&
                reference == (_wordParagraph?.ParagraphNode ?? default) && !HasMeaningfulAnchorContent(reference)) {
                reference.Remove();
            }

            var newParagraph = WordParagraph.Wrap(_document, paragraph);
            if (_headerFooter != null) newParagraph.Parent = _headerFooter;
            newParagraph.MarkInlineEdit(paragraph);
            newParagraph._list = this;
            _listItems.Add(newParagraph);
            if (text != null) {
                newParagraph.Text = text;
            }

            if (isHeadingList) {
                newParagraph.Style = WordParagraphStyleIds.GetStyle(levelIndex);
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
        /// list.StartNumberingValue(3);
        /// list.AddItem("Starts at three");
        /// ]]></code>
        /// </example>
        [PowerForge.Fluent.FluentMutator]
        internal void SetStartNumberingValue(int value, int level = 0) {
            ArgumentOutOfRangeException.ThrowIfNegative(level);

            var levels = Numbering.Levels;
            var targetLevel = levels.FirstOrDefault(l => l.LevelIndex == level && l.Node.HasAttribute(OfficeIMO.Core.Internal.OpenXml.OfficeXmlNamespaces.WordprocessingML, "ilvl"))
                ?? (levels.Count > level ? levels[level] : null);
            targetLevel?.SetStartNumberingValue(value);

            OfficeXmlNode numbering = _document.GetNumberingNode(create: false);
            foreach (OfficeXmlNode instance in numbering.Children(WList, "num")) {
                if (instance.WInt32("numId") != _numberId) continue;

                OfficeXmlNode levelOverride = default;
                foreach (OfficeXmlNode candidate in instance.Children(WList, "lvlOverride")) {
                    if (candidate.WInt32("ilvl") != level) continue;
                    levelOverride = candidate;
                    break;
                }
                if (levelOverride.IsNone) {
                    levelOverride = AppendNumberingElement(instance, "lvlOverride");
                    levelOverride.SetAttribute(WList, "ilvl", level.ToString(System.Globalization.CultureInfo.InvariantCulture));
                }

                OfficeXmlNode start = levelOverride.Child(WList, "startOverride");
                if (start.IsNone) start = AppendNumberingElement(levelOverride, "startOverride");
                start.SetAttribute(WList, "val", value.ToString(System.Globalization.CultureInfo.InvariantCulture));
                if (numbering.Tree != null) _document._ownedModel?.MarkChanged();
                break;
            }
        }

        /// <summary>
        /// Determines the insertion reference for a new item. When an anchor paragraph is supplied, it is used only for the
        /// first insertion; subsequent items are chained after the last list item to preserve order.
        /// </summary>
        /// <param name="wordParagraph">Anchor paragraph requested for the insertion.</param>
        /// <param name="preferSuppliedReference">When <c>true</c>, use the supplied anchor even after the list already has items.</param>
        /// <returns>The paragraph after which the item is inserted, if any.</returns>
        private OfficeXmlNode GetInsertionReference(WordParagraph? wordParagraph, bool preferSuppliedReference) {
            if (wordParagraph != null) {
                if (preferSuppliedReference) return wordParagraph.ParagraphNode;
                return ListItems.LastOrDefault()?.ParagraphNode ?? wordParagraph.ParagraphNode;
            }
            return _listItems.Count == 0 ? _wordParagraph?.ParagraphNode ?? default : default;
        }

        private static OfficeXmlNode TerminalExtension(OfficeXmlNode parent) {
            OfficeXmlNode last = parent.LastChild;
            return last.LocalName == "extLst" ? last : default;
        }

        private static bool HasMeaningfulAnchorContent(OfficeXmlNode paragraph) {
            OfficeXmlNode properties = paragraph.Child(WList, "pPr");
            if (properties.HasChildren() || properties.HasAttributes) return true;
            foreach (OfficeXmlNode element in paragraph.DescendantsSkippingExtLst()) {
                if (element.Is(WList, "t")) {
                    if (!string.IsNullOrWhiteSpace(element.InnerText)) return true;
                } else if (!element.Is(WList, "pPr") && !element.Is(WList, "r") && !element.Is(WList, "rPr")) {
                    return true;
                }
            }
            return false;
        }

        internal void RemoveItem(WordParagraph paragraph) {
            _listItems.Remove(paragraph);
        }

        /// <summary>
        /// Removes the list from the document including all list items.
        /// </summary>
        /// <remarks>If no other list references the underlying numbering definition, it is deleted from the document.</remarks>
        public void Remove() {
            foreach (OfficeXmlNode paragraph in _listItems.Select(item => item.ParagraphNode).Distinct()) {
                if (!paragraph.Parent.IsNone) _document.RemoveContentWithOwnedParts(paragraph);
            }
            _listItems.Clear();

            if (_document.GetNumberingNode(create: false).IsNone || HasNumberingReferences()) return;
            OfficeXmlNode numbering = _document.GetNumberingNode(create: false);
            OfficeXmlNode definition = GetAbstractNum();
            OfficeXmlNode instance = numbering.WElements("num").FirstOrDefault(node => node.WInt32("numId") == _numberId);
            if (!instance.IsNone) instance.Remove();
            if (!definition.IsNone && !numbering.WElements("num")
                .Any(node => node.WChild("abstractNumId").WInt32("val") == _abstractId)) definition.Remove();

            if (numbering.FirstChild.IsNone) {
                _document.RemoveNumberingPart();
            } else {
                WordListNumbering.NotifyChanged(numbering, _document._ownedModel);
            }
        }

        private bool HasNumberingReferences() {
            if (_numberId <= 0) return false;
            foreach (var story in WordFieldInventory.EnumerateStories(_document)) {
                if (story.Root.Tree is not { } tree) continue;
                foreach (OfficeXmlNode number in WordElementIndex.ReferencesToList(tree, _numberId)) {
                    OfficeXmlNode properties = number.Parent.Parent;
                    if (number.Parent.Is(WList, "numPr") && properties.Is(WList, "pPr") && WordParagraph.IsStoryParagraph(properties.Parent)) return true;
                }
            }
            return IsUsedByStyles() && HasStyledItems();
        }

        /// <summary>Whether a paragraph can get the list from its style alone: the style names the list, or a list level names a style.</summary>
        private bool IsUsedByStyles() {
            WordPartView? main = WordPackageView.For(_document).Main;
            foreach (string type in new[] { WordPackageView.StylesRelationshipType, WordPackageView.StylesWithEffectsRelationshipType }) {
                if (main?.FirstPart(type)?.Root.Tree is { } styles && WordElementIndex.ReferencesToList(styles, _numberId).Count > 0) return true;
            }
            if (_document.GetNumberingNode(create: false).Tree is not { } numbering) return false;
            // Definitions that share an identity are read as one.
            string? identity = GetAbstractNum().ChildVal("nsid");
            foreach (OfficeXmlNode linked in WordElementIndex.LevelsLinkedToStyles(numbering)) {
                OfficeXmlNode definition = linked.Ancestor(WList, "abstractNum");
                if (definition.IsNone ? linked.Ancestor(WList, "num").WInt32("numId") == _numberId
                    : definition.WInt32("abstractNumId") == _abstractId || !string.IsNullOrEmpty(identity) && string.Equals(definition.ChildVal("nsid"), identity, StringComparison.OrdinalIgnoreCase)) return true;
            }
            return false;
        }

        private bool HasStyledItems() {
            WordListNumberingResolver.StyleCatalog catalog = WordListNumberingResolver.CreateStyleCatalog(_document);
            foreach (var story in WordFieldInventory.EnumerateStories(_document)) {
                foreach (OfficeXmlNode paragraph in WordFieldInventory.EnumerateFieldContent(story.Root)) {
                    if (!WordParagraph.IsStoryParagraph(paragraph) ||
                        paragraph.WChild("pPr").WChild("numPr").WChild("numId").WInt32("val").HasValue) continue;
                    if (WordListNumberingResolver.TryResolve(paragraph, _document, out var resolved, catalog) &&
                        resolved.NumberId == _numberId) return true;
                }
            }
            return false;
        }

        /// <summary>
        /// Creates a copy of this list after the last item.
        /// </summary>
        /// <returns>The newly created <see cref="WordList"/>.</returns>
        /// <exception cref="InvalidOperationException">Thrown when the list contains no items.</exception>
        public WordList Clone() {
            OfficeXmlNode reference = ListItems.LastOrDefault()?.ParagraphNode ?? default;
            if (reference.IsNone) {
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
            return Clone(paragraph.ParagraphNode, after);
        }

        /// <summary>
        /// Merges another list into this list.
        /// </summary>
        /// <param name="documentList">The list whose items should be moved into this instance.</param>
        /// <remarks>The source list is removed after its items are transferred.</remarks>
        public void Merge(WordList documentList) {
            foreach (var item in documentList.ListItems.ToList()) {
                OfficeXmlNode id = item.ParagraphNode.Child(WList, "pPr").Child(WList, "numPr").Child(WList, "numId");
                if (!id.IsNone) {
                    id.SetAttribute(WList, "val", _numberId.ToString(CultureInfo.InvariantCulture));
                    item.MarkInlineEdit(id);
                }
                documentList._listItems.Remove(item);
                _itemStyles = default;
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

            list.Numbering.AddLevel(list.CreateBulletLevel(symbol, fontFamily, color, fontSize));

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
        internal static WordList AddPictureBulletList(WordDocument document, Stream imageStream, string fileName) {
            ArgumentNullException.ThrowIfNull(document);
            ArgumentNullException.ThrowIfNull(imageStream);

            OfficeXmlNode numbering = document.GetNumberingNode(create: true);
            EnsureRestartNumberingCompatibility(numbering);

            int pictureId = 0;
            foreach (OfficeXmlNode bullet in numbering.Children(WList, "numPicBullet")) {
                pictureId = Math.Max(pictureId, bullet.WInt32("numPicBulletId") ?? 0);
            }
            if (pictureId == int.MaxValue) throw new InvalidOperationException("The picture bullet identifier range is exhausted.");
            pictureId++;
            document.GetNextNumberingIds(numbering, out _, out _);

            // Word draws the picture as high as the text when the shape has the size of the picture itself, up to its largest page.
            double width = 12D, height = 12D;
            string relationshipId = Helpers.UseSeekableImageStream(imageStream, preparedImageStream => {
                var image = Helpers.GetImageCharacteristics(preparedImageStream, fileName);
                if (image.Width > 0 && image.Height > 0) {
                    double scale = 0.75D * Math.Min(1D, 1584D / 0.75D / Math.Max(image.Width, image.Height));
                    width = image.Width * scale;
                    height = image.Height * scale;
                }
                preparedImageStream.Position = 0;
                return document.AddNumberingImage(preparedImageStream, image.Type);
            });

            OfficeXmlNode pictureBullet = AppendNumberingElement(numbering, "numPicBullet");
            pictureBullet.SetAttribute(WList, "numPicBulletId", pictureId.ToString(CultureInfo.InvariantCulture));
            WordEmbeddedObject.AppendPictureBulletShape(pictureBullet, pictureId, relationshipId, width, height);

            var list = document.AddList(WordListStyle.Custom);
            list.Numbering.RemoveAllLevels();
            OfficeXmlNode pictureDefinition = NewDefinition(WordListStyles.PictureBulletMarkup, list._abstractId);
            pictureDefinition.ContentDescendants(WList, "lvlPicBulletId").First().SetAttribute(WList, "val",
                pictureId.ToString(CultureInfo.InvariantCulture));
            list.ReplaceAbstractNum(pictureDefinition);
            return list;
        }

        /// <summary>
        /// Creates a custom bullet list using an image file as the bullet symbol.
        /// </summary>
        /// <param name="document">Parent document where the list will be added.</param>
        /// <param name="imagePath">Path to the image file.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        internal static WordList AddPictureBulletList(WordDocument document, string imagePath) {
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
                    this.Numbering.AddLevel(last.Clone(preserveMarkup: true));
                }
            }

            if (currentCount == 0 && levelIndex > 1) {
                var placeholder = CreateBulletLevel(symbol, fontFamily, color, fontSize);
                while (this.Numbering.Levels.Count < levelIndex - 1) {
                    this.Numbering.AddLevel(placeholder.Clone());
                }
            }

            var newLevel = CreateBulletLevel(symbol, fontFamily, color, fontSize);
            WordListNumbering numbering = Numbering;
            return new WordListLevel(numbering.AddLevel(newLevel), numbering);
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
