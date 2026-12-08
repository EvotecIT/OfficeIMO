using OfficeIMO.Drawing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;

namespace OfficeIMO.Word {
    // Provides public methods for manipulating a Word document.
    public partial class WordDocument {
        /// <summary>
        /// Appends a paragraph to the document body.
        /// </summary>
        /// <param name="wordParagraph">Optional paragraph to append. When <c>null</c> a new paragraph is created.</param>
        /// <returns>The added <see cref="WordParagraph"/> instance.</returns>
        public WordParagraph AddParagraph(WordParagraph? wordParagraph = null) {
            if (_ownedModel is { } model) {
                if (wordParagraph is null) return WordOwnedParagraphs.AddParagraph(this, model, withRun: false);

                if (wordParagraph._document?._movedNodes != null) wordParagraph.FollowMovedNodes();
                if ((ReferenceEquals(wordParagraph._document, this) || wordParagraph._document?.IsDetachedParagraphHost == true) &&
                    wordParagraph._ownedTree != null) {
                    OfficeXmlNode paragraph = wordParagraph.ParagraphNode;
                    if (paragraph.Exists) {
                        var ownedBody = new OfficeXmlNode(model.Document, model.Body);
                        WordParagraph.EnsureParagraphCanBeInserted(this, ownedBody, wordParagraph,
                            "append a paragraph to the document body");
                        WordOwnedEdits.PrepareBodyEdit(model);
                        if (ReferenceEquals(paragraph.Tree, model.Document)) {
                            if (paragraph.Parent.Exists) paragraph.RemoveKeepingLeadingMarkup();
                            ownedBody.InsertBefore(paragraph, GetBodyInsertionBoundary(ownedBody));
                        } else {
                            // A paragraph detached in another tree is copied into the body.
                            if (paragraph.Parent.Exists) throw new InvalidOperationException("The paragraph is already attached.");
                            wordParagraph.InsertDetached(this, ownedBody, GetBodyInsertionBoundary(ownedBody));
                        }
                        WordRevisionRecorder.RecordInsertedParagraph(this, wordParagraph.ParagraphNode);
                        model.MarkChanged();
                        wordParagraph.Parent = Sections.Count > 0 ? Sections[Sections.Count - 1] : null;
                        return wordParagraph;
                    }
                }
            }
            if (wordParagraph is null) {
                // we create paragraph (and within that add it to document)
                wordParagraph = new WordParagraph(this, newParagraph: true, newRun: false);
            }

            OfficeXmlNode body = this.MainBodyNode();
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            WordParagraph.EnsureParagraphCanBeInserted(this, body, wordParagraph, "append a paragraph to the document body");
            InsertAuthoredBodyBlock(body, wordParagraph.ParagraphNode);
            WordRevisionRecorder.RecordInsertedParagraph(this, wordParagraph.ParagraphNode);
            wordParagraph.Parent = Sections.Count > 0 ? Sections[Sections.Count - 1] : null;
            return wordParagraph;
        }

        /// <summary>
        /// Adds a new paragraph containing the specified text.
        /// </summary>
        /// <param name="text">Text for the paragraph.</param>
        /// <returns>The created <see cref="WordParagraph"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddParagraph(string text) {
            text ??= string.Empty;
            if (_ownedModel is { } model) {
                if (text.IndexOfAny(WordParagraph.SimpleRunUnsupportedCharacters) < 0) {
                    WordParagraph ownedParagraph = OfficeIMO.Word.OpenXml.WordOwnedParagraphs.AddParagraph(this, model, withRun: true);
                    ownedParagraph.Text = text;
                    return ownedParagraph;
                }
                return OfficeIMO.Word.OpenXml.WordOwnedParagraphs.AddParagraph(this, model, withRun: false).AddText(text);
            }
            if (text.IndexOfAny(WordParagraph.SimpleRunUnsupportedCharacters) < 0) {
                var paragraph = new WordParagraph(this, newParagraph: true, newRun: true);
                paragraph.InlineRunNode.Append(WordConverterNodes.CreateDetachedPreservedText(text, paragraph.InlineRunNode));
                return AddParagraph(paragraph);
            }

            return AddParagraph().AddText(text);
        }

        /// <summary>
        /// Inserts a page break into the document.
        /// </summary>
        /// <returns>The created <see cref="WordParagraph"/> representing the page break.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddPageBreak() => AddBodyBreak("page");

        /// <summary>
        /// Inserts a break into the document.
        /// </summary>
        /// <param name="breakType">Type of break to insert.</param>
        /// <returns>The created <see cref="WordParagraph"/> containing the break.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddBreak(WordBreakType? breakType = null) => AddBodyBreak(WordBreak.TokenFor(breakType ?? WordBreakType.Page));

        private WordParagraph AddBodyBreak(string token) {
            if (_ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode body = WordInlineCollections.Body(this);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            OfficeXmlNode paragraph = body.CreateElement(W, "p");
            OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(W, "r"));
            run.Append(run.CreateElement(W, "br")).SetAttribute(W, "type", token);
            InsertAuthoredBodyBlock(body, paragraph);
            WordParagraph result = WordParagraph.Wrap(this, paragraph, run);
            result.Parent = Sections.LastOrDefault();
            return result;
        }

        /// <summary>
        /// Determines whether a paragraph style with the specified identifier exists in the document.
        /// </summary>
        /// <param name="styleId">The case-sensitive style identifier to look for.</param>
        /// <returns><c>true</c> if the style exists; otherwise, <c>false</c>.</returns>
        public bool StyleExists(string styleId) {
            if (string.IsNullOrWhiteSpace(styleId)) {
                return false;
            }
            OfficeXmlNode styles = WordPackageView.For(this).Main?.FirstPart(WordPackageView.StylesRelationshipType)?.RootNamed(W, "styles") ?? default;
            return styles.ModelChildren("style").Any(style => string.Equals(style.WAttr("styleId"), styleId, StringComparison.Ordinal));
        }

        /// <summary>
        /// Adds a hyperlink pointing to an external URI.
        /// </summary>
        /// <param name="text">Display text for the hyperlink.</param>
        /// <param name="uri">Target URI.</param>
        /// <param name="addStyle">Whether to apply hyperlink style.</param>
        /// <param name="tooltip">Tooltip for the hyperlink.</param>
        /// <param name="history">Whether to track link history.</param>
        /// <returns>The created <see cref="WordHyperLink"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordHyperLink AddHyperLink(string text, Uri uri, bool addStyle = false, string tooltip = "", bool history = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(text);

            if (uri == null) {
                throw new ArgumentException("Uri cannot be null.", nameof(uri));
            }

            return this.AddParagraph().AddHyperLink(text, uri, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds an internal hyperlink pointing to a bookmark.
        /// </summary>
        /// <param name="text">Display text for the hyperlink.</param>
        /// <param name="anchor">Bookmark anchor.</param>
        /// <param name="addStyle">Whether to apply hyperlink style.</param>
        /// <param name="tooltip">Tooltip for the hyperlink.</param>
        /// <param name="history">Whether to track link history.</param>
        /// <returns>The created <see cref="WordHyperLink"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordHyperLink AddHyperLink(string text, string anchor, bool addStyle = false, string tooltip = "", bool history = true) {
            ArgumentException.ThrowIfNullOrWhiteSpace(text);

            ArgumentException.ThrowIfNullOrWhiteSpace(anchor);

            return this.AddParagraph().AddHyperLink(text, anchor, addStyle, tooltip, history);
        }

        /// <summary>
        /// Adds the chart to the document. The type of chart is determined by the type of data passed in.
        /// You can use multiple:
        /// .AddBar() to add a bar chart
        /// .AddLine() to add a line chart
        /// .AddPie() to add a pie chart
        /// .AddArea() to add an area chart
        /// .AddScatter() to add a scatter chart
        /// .AddRadar() to add a radar chart
        /// .AddBar3D() to add a 3-D bar chart.
        /// .AddPie3D() to add a 3-D pie chart.
        /// .AddLine3D() to add a 3-D line chart.
        /// You can't mix and match the types of charts, except bar and line which can coexist in a combo chart.
        /// </summary>
        /// <param name="title">The title.</param>
        /// <param name="roundedCorners">if set to <c>true</c> [rounded corners].</param>
        /// <param name="width">The width.</param>
        /// <param name="height">The height.</param>
        /// <returns>WordChart</returns>
        public WordChart AddChart(string title = "", bool roundedCorners = false, OfficeLength? width = null, OfficeLength? height = null) {
            var paragraph = this.AddParagraph();
            var chartInstance = new WordChart(this, paragraph, title, roundedCorners, width, height);
            return chartInstance;
        }

        /// <summary>
        /// Creates a chart ready for combining bar and line series.
        /// Use <see cref="WordChart.AddCategories"/> to supply category labels
        /// and then call <see cref="WordChart.AddBar{T}(string,IEnumerable{T},OfficeIMO.OfficeColor)"/> or
        /// <see cref="WordChart.AddLine"/> to add data. The call to <c>AddCategories</c> must be performed
        /// before adding any series so both chart types share the same axes.
        /// </summary>
        public WordChart AddComboChart(string title = "", bool roundedCorners = false, OfficeLength? width = null, OfficeLength? height = null) {
            return AddChart(title, roundedCorners, width, height);
        }

        /// <summary>
        /// Creates a list using one of the built-in numbering styles.
        /// For manually configured lists prefer <see cref="AddCustomList"/>.
        /// </summary>
        [PowerForge.Fluent.FluentScope]
        public WordList AddList(WordListStyle style) {
            WordList wordList = new WordList(this);
            wordList.AddList(style);
            return wordList;
        }

        /// <summary>
        /// Adds a bulleted list using the default bulleted style.
        /// </summary>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddListBulleted() {
            return AddList(WordListStyle.Bulleted);
        }

        /// <summary>
        /// Adds a numbered list using the default numbering style.
        /// </summary>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddListNumbered() {
            return AddList(WordListStyle.Numbered);
        }

        /// <summary>
        /// Adds a custom bullet list with formatting options.
        /// </summary>
        /// <param name="symbol">Bullet symbol.</param>
        /// <param name="fontFamily">Font family for the symbol.</param>
        /// <param name="color">Color of the symbol.</param>
        /// <param name="fontSize">Font size.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public WordList AddCustomBulletList(char symbol, string fontFamily, OfficeIMO.OfficeColor? color, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            return WordList.AddCustomBulletList(this, symbol, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Adds a custom bullet list with formatting options.
        /// </summary>
        /// <param name="symbol">Bullet symbol.</param>
        /// <param name="fontFamily">Font family for the symbol.</param>
        /// <param name="color">Bullet color.</param>
        /// <param name="fontSize">Font size in points.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public WordList AddCustomBulletList(WordBulletSymbol symbol, string fontFamily, OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            return WordList.AddCustomBulletList(this, symbol, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Adds a custom bullet list using the specified formatting.
        /// </summary>
        /// <param name="kind">Bullet level kind.</param>
        /// <param name="fontFamily">Font family for the bullet.</param>
        /// <param name="color">Bullet color.</param>
        /// <param name="fontSize">Font size in points.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        /// <example>
        /// <code><![CDATA[
        /// using WordDocument document = WordDocument.Create(filePath);
        ///
        /// WordList list = document.AddCustomBulletList(
        ///     WordListLevelKind.BulletSquareSymbol,
        ///     "Courier New",
        ///     OfficeIMO.OfficeColor.Red,
        ///     fontSize: global::OfficeIMO.OfficeLength.Points(16));
        ///
        /// list.AddItem("Custom bullet item");
        /// document.Save();
        /// ]]></code>
        /// </example>
#pragma warning disable RS0026 // Existing overload shape; only the colour parameter type changed.
        public WordList AddCustomBulletList(WordListLevelKind kind, string fontFamily, OfficeIMO.OfficeColor? color = null, global::OfficeIMO.OfficeLength? fontSize = null) {
#pragma warning restore RS0026
            return WordList.AddCustomBulletList(this, kind, fontFamily, color, fontSize);
        }

        /// <summary>
        /// Creates a bullet list where the bullet symbol is provided as an image.
        /// </summary>
        /// <param name="imageStream">Stream containing the image data.</param>
        /// <param name="fileName">File name used to determine the image type.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddPictureBulletList(Stream imageStream, string fileName) {
            return WordList.AddPictureBulletList(this, imageStream, fileName);
        }

        /// <summary>
        /// Creates a bullet list where the bullet symbol is loaded from an image file.
        /// </summary>
        /// <param name="imagePath">Path to the image file.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddPictureBulletList(string imagePath) {
            return WordList.AddPictureBulletList(this, imagePath);
        }

        /// <summary>
        /// Creates a custom list with no predefined levels for manual configuration.
        /// </summary>
        /// <returns>The created <see cref="WordList"/>.</returns>
        /// <example>
        /// <code><![CDATA[
        /// using WordDocument document = WordDocument.Create(filePath);
        ///
        /// WordList list = document.AddCustomList();
        /// list.AddListLevel(1, WordListLevelKind.BulletSquareSymbol, "Courier New", color: OfficeIMO.OfficeColor.Parse("#FF0000"), fontSize: global::OfficeIMO.OfficeLength.Points(14));
        /// list.AddListLevel(5, WordListLevelKind.BulletBlackCircle, "Arial", color: OfficeIMO.OfficeColor.Parse("#00FF00"), fontSize: global::OfficeIMO.OfficeLength.Points(10));
        ///
        /// list.AddItem("First level item");
        /// list.AddItem("Fifth level item", 4);
        /// document.Save();
        /// ]]></code>
        /// </example>
        public WordList AddCustomList() {
            return WordList.AddCustomList(this);
        }

        /// <summary>
        /// Creates a list configured for a table of contents.
        /// </summary>
        /// <param name="style">Numbering style to apply.</param>
        /// <returns>The created <see cref="WordList"/>.</returns>
        public WordList AddTableOfContentList(WordListStyle style) {
            WordList wordList = new WordList(this, true);
            wordList.AddList(style);
            return wordList;
        }

        /// <summary>
        /// Creates a numbering definition that can be customized and reused.
        /// </summary>
        /// <returns>The created <see cref="WordListNumbering"/>.</returns>
        public WordListNumbering CreateNumberingDefinition() {
            return WordListNumbering.CreateNumberingDefinition(this);
        }

        /// <summary>
        /// Retrieves a numbering definition by its identifier.
        /// </summary>
        /// <param name="abstractNumberId">Identifier of the numbering definition.</param>
        /// <returns>The <see cref="WordListNumbering"/> if found; otherwise, <c>null</c>.</returns>
        public WordListNumbering? GetNumberingDefinition(int abstractNumberId) {
            return WordListNumbering.GetNumberingDefinition(this, abstractNumberId);
        }

        /// <summary>
        /// Adds a table to the end of the document body.
        /// </summary>
        /// <param name="rows">Number of rows to create.</param>
        /// <param name="columns">Number of columns to create.</param>
        /// <param name="tableStyle">Optional table style to apply.</param>
        /// <returns>The inserted <see cref="WordTable"/> instance.</returns>
#pragma warning disable RS0026 // This existing count-based overload changes only its default style; its required int arguments remain distinct.
        [PowerForge.Fluent.FluentScope]
        public WordTable AddTable(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            WordTable wordTable = new WordTable(this, rows, columns, tableStyle);
            return wordTable;
        }
#pragma warning restore RS0026

        /// <summary>
        /// Creates a table without inserting it into the document.
        /// </summary>
        /// <param name="rows">Number of rows to create.</param>
        /// <param name="columns">Number of columns to create.</param>
        /// <param name="tableStyle">Optional table style to apply.</param>
        /// <returns>The newly created <see cref="WordTable"/>.</returns>
        public WordTable CreateTable(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            return WordTable.Create(this, rows, columns, tableStyle);
        }

        /// <summary>
        /// Inserts an existing table after the provided paragraph.
        /// </summary>
        /// <param name="anchor">Paragraph after which the table will be inserted.</param>
        /// <param name="table">Table instance to insert.</param>
        /// <returns>The inserted <see cref="WordTable"/>.</returns>
        public WordTable InsertTableAfter(WordParagraph anchor, WordTable table) {
            ArgumentNullException.ThrowIfNull(anchor);
            ArgumentNullException.ThrowIfNull(table);

            OfficeXmlNode paragraph = anchor.ParagraphNode;
            if (paragraph.Parent.IsNone) throw new InvalidOperationException("The paragraph has no parent.");
            // Reading the anchor's element follows it to where it was attached, so its document is the one holding it now.
            if (!ReferenceEquals(anchor._document, this) ||
                (paragraph.Tree is { } tree && _ownedModel is { } model && !OwnsWordTree(model, tree))) {
                throw new InvalidOperationException("The anchor paragraph belongs to a different document.");
            }
            if (table.TableNode.Parent.Exists) throw new InvalidOperationException("The table already has a parent.");
            // A table built in the body's tree and inserted in a header is copied there, and its wrappers follow the copy.
            WordMovedNodes.Insert(table.Document, this, paragraph.Parent, table.TableNode, paragraph.NextSibling);
            _ownedModel?.MarkChanged();
            return table;
        }

        /// <summary>
        /// Inserts a paragraph at the specified index within the body.
        /// </summary>
        /// <param name="index">Zero-based position at which to insert the paragraph.</param>
        /// <param name="paragraph">Optional paragraph to insert. When <c>null</c> a new paragraph is created.</param>
        /// <returns>The inserted <see cref="WordParagraph"/>.</returns>
        public WordParagraph InsertParagraphAt(int index, WordParagraph? paragraph = null) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            if (paragraph?._document?._movedNodes != null) paragraph.FollowMovedNodes();
            OfficeXmlNode body = WordInlineCollections.Body(this);
            if (body.IsNone) throw new InvalidOperationException("Document body is missing.");
            OfficeXmlNode[] paragraphs = body.ModelChildren("p").ToArray();
            ArgumentOutOfRangeException.ThrowIfGreaterThan(index, paragraphs.Length);
            OfficeXmlNode inserted = paragraph?.ParagraphNode ?? default;
            if (inserted.Parent.Exists) throw new InvalidOperationException("The paragraph already has a parent.");
            if (inserted.IsNone) {
                inserted = body.CreateElement(W, "p");
                inserted.Append(inserted.CreateElement(W, "pPr"));
            }
            WordParagraph result = paragraph ?? WordParagraph.Wrap(this, inserted);
            WordParagraph.EnsureParagraphCanBeInserted(this, body, result, "insert a paragraph at the requested body index");
            if (_ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
            OfficeXmlNode reference = index == paragraphs.Length ? GetBodyInsertionBoundary(body) : paragraphs[index];
            if (paragraph != null) paragraph.InsertDetached(this, body, reference);
            else body.InsertBefore(inserted, reference);
            WordRevisionRecorder.RecordInsertedParagraph(this, result.ParagraphNode);
            _ownedModel?.MarkChanged();
            return result;
        }

        /// <summary>
        /// Updates page and total page number fields.
        /// When a table of contents is present the document is flagged to refresh
        /// fields on open so Word can update the TOC.
        /// </summary>
        public void UpdateFields() {
            WordFieldUpdater.UpdatePageCounters(this);
        }

        /// <summary>
        /// Updates page and total page number fields, using the supplied options for supported deterministic field refresh.
        /// </summary>
        /// <param name="options">Options controlling deterministic field refresh behavior.</param>
        public void UpdateFields(WordFieldUpdateOptions options) {
            UpdateFieldsAndGetReport(options);
        }

        /// <summary>
        /// Adds a table of contents to the current document.
        /// </summary>
        /// <param name="tableOfContentStyle">Optional style to use when creating the table of contents.</param>
        /// <param name="minLevel">Minimum heading level to include (1..9).</param>
        /// <param name="maxLevel">Maximum heading level to include (1..9).</param>
        /// <param name="title">Optional title replacing the template title.</param>
        /// <param name="insertAtTop">Places the table of contents before existing body content.</param>
        /// <returns>The created <see cref="WordTableOfContent"/> instance.</returns>
        [PowerForge.Fluent.FluentScope("TableOfContents")]
        public WordTableOfContent AddTableOfContent(
            WordTableOfContentsStyle tableOfContentStyle = WordTableOfContentsStyle.Template1,
            int minLevel = 1,
            int maxLevel = 3,
            string? title = null,
            bool insertAtTop = false) {
            WordTableOfContent wordTableContent = new WordTableOfContent(this, tableOfContentStyle, minLevel, maxLevel);
            if (title != null) wordTableContent.Text = title;
            _tableOfContentIndex = wordTableContent.PositionInBody(insertAtTop ? 0 : (int?)null);
            _tableOfContentStyle = tableOfContentStyle;
            return wordTableContent;
        }

        /// <summary>
        /// Removes the current table of contents from the document if one exists.
        /// </summary>
        public void RemoveTableOfContent() {
            var toc = TableOfContent;
            if (toc is not null) {
                if (!toc.TryRemoveOwnedTable()) toc.SdtNode.Remove();
                _tableOfContentIndex = null;
            }
        }

        /// <summary>
        /// Removes the existing table of contents and creates a new one at the same location.
        /// </summary>
        /// <returns>The newly created <see cref="WordTableOfContent"/>.</returns>
        public WordTableOfContent RegenerateTableOfContent() {
            var toc = TableOfContent;
            var style = _tableOfContentStyle ?? WordTableOfContentsStyle.Template1;
            int index = _tableOfContentIndex ?? toc?.PositionInBody(null) ?? -1;
            RemoveTableOfContent();
            var newToc = new WordTableOfContent(this, style);
            _tableOfContentIndex = newToc.PositionInBody(index);
            return newToc;
        }

        /// <summary>
        /// Adds a built-in cover page to the document.
        /// </summary>
        /// <param name="coverPageTemplate">Cover page template to use.</param>
        /// <returns>The created <see cref="WordCoverPage"/>.</returns>
        public WordCoverPage AddCoverPage(WordCoverPageTemplate coverPageTemplate) {
            WordCoverPage wordCoverPage = new WordCoverPage(this, coverPageTemplate);
            return wordCoverPage;
        }

        /// <summary>
        /// Inserts a text box into the document.
        /// </summary>
        /// <param name="text">Initial text for the text box.</param>
        /// <param name="wrapTextImage">Text wrapping option.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordImageTextWrapping wrapTextImage = WordImageTextWrapping.Square) {
            WordTextBox wordTextBox = new WordTextBox(this, text, wrapTextImage);
            return wordTextBox;
        }

        /// <summary>
        /// Inserts a VML text box into the document.
        /// </summary>
        public WordTextBox AddTextBoxVml(string text) {
            var paragraph = this.AddParagraph();
            return paragraph.AddTextBoxVml(text);
        }

        /// <summary>
        /// Adds a basic shape to the document in a new paragraph.
        /// </summary>
        /// <param name="shapeType">Type of shape to create.</param>
        /// <param name="width">Width or line end X.</param>
        /// <param name="height">Height or line end Y.</param>
        /// <param name="fillColor">Fill color; white when omitted.</param>
        /// <param name="strokeColor">Stroke color; black when omitted.</param>
        /// <param name="strokeWeight">Stroke thickness; one point when omitted.</param>
        /// <param name="arcSize">Corner roundness fraction for rounded rectangles.</param>
        /// <returns>The created <see cref="WordShape"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordShape AddShape(WordShapeType shapeType, OfficeLength width, OfficeLength height,
            OfficeColor? fillColor = null, OfficeColor? strokeColor = null, OfficeLength? strokeWeight = null, double arcSize = 0.25) {
            var paragraph = AddParagraph();
            return paragraph.AddShape(shapeType, width, height, fillColor, strokeColor, strokeWeight, arcSize);
        }

        /// <summary>
        /// Adds a DrawingML shape to the document in a new paragraph.
        /// </summary>
        /// <param name="shapeType">Type of shape to create.</param>
        /// <param name="width">Width.</param>
        /// <param name="height">Height.</param>
        public WordShape AddShapeDrawing(WordShapeType shapeType, OfficeLength width, OfficeLength height) {
            var paragraph = AddParagraph();
            return paragraph.AddShapeDrawing(shapeType, width, height);
        }

        /// <summary>
        /// Adds a DrawingML shape anchored at an absolute position on the page in a new paragraph.
        /// </summary>
        public WordShape AddShapeDrawing(WordShapeType shapeType, OfficeLength width, OfficeLength height, OfficeLength left, OfficeLength top) {
            var paragraph = AddParagraph();
            return paragraph.AddShapeDrawing(shapeType, width, height, left, top);
        }

        /// <summary>
        /// Inserts a SmartArt diagram into the document.
        /// </summary>
        /// <param name="type">Layout type of the SmartArt.</param>
        /// <returns>The created <see cref="WordSmartArt"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordSmartArt AddSmartArt(WordSmartArtType type) {
            var paragraph = AddParagraph();
            var smartArt = new WordSmartArt(this, paragraph, type);
            return smartArt;
        }


        /// <summary>
        /// Inserts a horizontal line into the document.
        /// </summary>
        /// <param name="lineType">Border style of the line.</param>
        /// <param name="color">Line color.</param>
        /// <param name="size">Line width in eighths of a point.</param>
        /// <param name="space">Space above and below the line.</param>
        /// <returns>The paragraph containing the line.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddHorizontalLine(WordBorderStyle? lineType = null, OfficeIMO.OfficeColor? color = null, uint size = 12, uint space = 1) {
            lineType ??= WordBorderStyle.Single;
            return this.AddParagraph().AddHorizontalLine(lineType.Value, color, size, space);
        }

        /// <summary>
        /// Adds a new section using the specified OfficeIMO break type.
        /// </summary>
        /// <param name="breakType">Section break type.</param>
        /// <returns>The created <see cref="WordSection"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordSection AddSection(WordSectionBreakType breakType) {
            return AddSectionCore(breakType);
        }

        /// <summary>
        /// Adds a new section using the document default break behavior.
        /// </summary>
        /// <returns>The created <see cref="WordSection"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordSection AddSection() {
            return AddSectionCore(WordSectionBreakType.NextPage);
        }

        private WordSection AddSectionCore(WordSectionBreakType breakType) {
            string breakToken = breakType.ToOpenXmlToken();
            return WordSection.AddOwnedSection(this, Model, breakToken);
        }

        /// <summary>
        /// Removes the section at the specified index.
        /// </summary>
        /// <param name="index">Zero based index of the section to remove.</param>
        public void RemoveSection(int index) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, this.Sections.Count);

            this.Sections[index].RemoveSection();
        }

        /// <summary>
        /// Clones the section at the specified index and inserts the clone after it.
        /// </summary>
        /// <param name="index">Zero based index of the section to clone.</param>
        /// <returns>The cloned <see cref="WordSection"/>.</returns>
        public WordSection CloneSection(int index) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, this.Sections.Count);

            return this.Sections[index].CloneSection();
        }

        /// <summary>
        /// Inserts a bookmark in a new paragraph.
        /// </summary>
        /// <param name="bookmarkName">Name of the bookmark.</param>
        /// <returns>The created <see cref="WordBookmark"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordBookmark AddBookmark(string bookmarkName) {
            return this.AddParagraph().AddBookmark(bookmarkName);
        }

        /// <summary>
        /// Inserts a citation field referencing the specified source tag.
        /// </summary>
        /// <param name="sourceTag">Tag of the bibliographic source.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        public WordField AddCitation(string sourceTag) {
            var field = new WordCitationField { SourceTag = sourceTag };
            return this.AddParagraph().AddField(field);
        }

        /// <summary>
        /// Adds a field to the document in a new paragraph.
        /// </summary>
        /// <param name="wordFieldType">Type of field to insert.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Whether to use advanced formatting.</param>
        /// <param name="parameters">Additional switch parameters.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordField AddField(WordFieldType wordFieldType, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false, List<string>? parameters = null) {
            return this.AddParagraph().AddField(wordFieldType, wordFieldFormat, customFormat!, advanced, parameters!);
        }

        /// <summary>
        /// Adds a field represented by a <see cref="WordFieldCode"/> to the document in a new paragraph.
        /// </summary>
        /// <param name="fieldCode">Field code instance describing instructions and switches.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Whether to use advanced formatting.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordField AddField(WordFieldCode fieldCode, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false) {
            return this.AddParagraph().AddField(fieldCode, wordFieldFormat, customFormat!, advanced);
        }

        /// <summary>
        /// Adds a field built using <see cref="WordFieldBuilder"/>.
        /// </summary>
        /// <param name="builder">Field builder instance.</param>
        /// <param name="advanced">Whether to use advanced formatting.</param>
        /// <returns>The created <see cref="WordField"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordField AddField(WordFieldBuilder builder, bool advanced = false) {
            return this.AddParagraph().AddField(builder, advanced);
        }

        /// <summary>
        /// Inserts an equation specified in OMML format.
        /// </summary>
        /// <param name="omml">OMML markup for the equation.</param>
        /// <returns>The created <see cref="WordParagraph"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordEquation AddEquation(string omml) {
            WordParagraph paragraph = this.AddParagraph();
            try {
                return paragraph.AddEquation(omml);
            } catch {
                // Invalid OMML must not leave an empty paragraph behind.
                RemoveContentWithOwnedParts(paragraph.ParagraphNode);
                throw;
            }
        }

        /// <summary>
        /// Embeds an object with a preview image.
        /// </summary>
        /// <param name="filePath">Path to the object file.</param>
        /// <param name="imageFilePath">Preview image path.</param>
        /// <param name="width">Optional physical width; defaults to 64.8 points.</param>
        /// <param name="height">Optional physical height; defaults to 64.8 points.</param>
        /// <returns>The created embedded object.</returns>
        public WordEmbeddedObject AddEmbeddedObject(string filePath, string imageFilePath, global::OfficeIMO.OfficeLength? width = null, global::OfficeIMO.OfficeLength? height = null) {
            return this.AddParagraph().AddEmbeddedObject(filePath, imageFilePath, width, height);
        }

        /// <summary>
        /// Embeds an object with custom options.
        /// </summary>
        /// <param name="filePath">Path to the object file.</param>
        /// <param name="options">Embedding options.</param>
        /// <returns>The created embedded object.</returns>
        public WordEmbeddedObject AddEmbeddedObject(string filePath, WordEmbeddedObjectOptions options) {
            return this.AddParagraph().AddEmbeddedObject(filePath, options);
        }

        /// <summary>
        /// Removes all watermarks from the document including headers.
        /// </summary>
        public void RemoveWatermark() {
            foreach (var section in this.Sections) {
                section.RemoveWatermark();
            }
        }

    }
}
