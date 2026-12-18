using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Reflection;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    // Contains public methods for editing paragraphs.
    public partial class WordParagraph {
        /// <summary>
        /// Adds an existing table, such as one from <see cref="WordDocument.CreateTable"/>, after this paragraph.
        /// </summary>
        /// <param name="table">Table to add. It must not already have a parent.</param>
        /// <returns>The added <see cref="WordTable"/>.</returns>
        public WordTable AddTableAfter(WordTable table) => _document.InsertTableAfter(this, table);

        /// <summary>
        /// Add a table after this paragraph and return the table.
        /// </summary>
        /// <param name="rows">The number of rows in the table.</param>
        /// <param name="columns">The number of columns in the table.</param>
        /// <param name="tableStyle">The optional style to be applied to the new table, defaults to TableGrid.</param>
        /// <returns>The new added table.</returns>
        public WordTable AddTableAfter(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            WordTable wordTable = new WordTable(this._document, this, rows, columns, tableStyle, after: true);
            return wordTable;
        }

        /// <summary>
        /// Add a table before this paragraph and return the table.
        /// </summary>
        /// <param name="rows">The number of rows in this table</param>
        /// <param name="columns">The number of columns in this table</param>
        /// <param name="tableStyle">The style of the table being added.</param>
        /// <returns>The new added table.</returns>
        public WordTable AddTableBefore(int rows, int columns, WordTableStyle tableStyle = WordTableStyle.TableGrid) {
            WordTable wordTable = new WordTable(this._document, this, rows, columns, tableStyle, after: false);
            return wordTable;
        }

        /// <summary>
        /// Embeds an object with custom options.
        /// </summary>
        /// <param name="path">Path to the object file.</param>
        /// <param name="options">Embedding options.</param>
        /// <returns>The created embedded object.</returns>
        public WordEmbeddedObject AddEmbeddedObject(string path, WordEmbeddedObjectOptions? options = null) {
            var wordEmbeddedObject = new WordEmbeddedObject(this, this._document, path, options ?? new WordEmbeddedObjectOptions());
            return wordEmbeddedObject;
        }

        /// <summary>
        /// Provides ability for configuration of Tabs in a paragraph
        /// by adding one or more TabStops
        /// </summary>
        /// <param name="position">The signed tab position, rounded to the nearest twip.</param>
        /// <param name="alignment">The optional alignment for the tabs.</param>
        /// <param name="leader">The optional rune to use before the tabs.</param>
        /// <returns>The added tabs.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTabStop AddTabStop(OfficeLength position, WordTabAlignment? alignment = null, WordTabLeader? leader = null) {
            alignment ??= WordTabAlignment.Left;
            leader ??= WordTabLeader.None;
            var wordTab = new WordTabStop(this);
            wordTab.AddTab(position, alignment.Value, leader.Value);
            return wordTab;
        }

        /// <summary>
        /// Adds a Tab to a paragraph
        /// </summary>
        /// <returns>The paragraph this is called on.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordParagraph AddTab() => AppendInlineRun("tab", type: null, inheritParent: false);

        /// <summary>
        /// Add a list after this paragraph.
        /// </summary>
        /// <param name="style">The style of this list.</param>
        /// <returns>The new list.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordList AddList(WordListStyle style) {
            WordList wordList = new WordList(this._document, this);
            wordList.AddList(style);
            return wordList;
        }

        /// <summary>Adds a paragraph holding a chart frame without data, which the typed and shared AddChart overloads fill.</summary>
        internal WordChart AddEmptyChart(string title = "", bool roundedCorners = false, OfficeLength? width = null, OfficeLength? height = null) =>
            new WordChart(this._document, AddParagraph(), title, roundedCorners, width, height);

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
            return new WordSmartArt(this._document, this.AddParagraph(), type);
        }

        /// <summary>
        /// Add a foot note for the current paragraph.
        /// </summary>
        /// <param name="text">The text of the note.</param>
        /// <returns>The footnote.</returns>
        /// <exception cref="InvalidOperationException">The paragraph is in a header or footer.</exception>
        public WordFootnote AddFootnote(string text) {
            if (_document._ownedModel != null && WordOwnedParagraphs.IsRunningStory(_ownedTree))
                throw new InvalidOperationException("Footnotes cannot be added to header or footer paragraphs.");
            var footerWordParagraph = new WordParagraph(this._document, true, true) {
                Text = text
            };

            var wordFootNote = WordFootnote.AddFootnote(this._document, this, footerWordParagraph);
            return wordFootNote;
        }

        /// <summary>
        /// Add an end note to the document for this paragraph.
        /// </summary>
        /// <param name="text">The text of the end note.</param>
        /// <returns>The end note.</returns>
        public WordEndnote AddEndnote(string text) {
            var endNoteWordParagraph = new WordParagraph(this._document, true, true);
            endNoteWordParagraph.Text = text;

            var wordEndNote = WordEndnote.AddEndnote(this._document, this, endNoteWordParagraph);
            return wordEndNote;

        }

        /// <summary>
        /// Adds a text box to the paragraph.
        /// </summary>
        /// <param name="text">Initial text inside the text box.</param>
        /// <param name="options">Wrapping and VML settings. A DrawingML text box with square wrapping is added by default.</param>
        /// <returns>The created <see cref="WordTextBox"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordTextBoxOptions? options = null) {
            ArgumentNullException.ThrowIfNull(text);
            if (options?.Vml == true) return AddVmlTextBox(text);
            return new WordTextBox(this._document, this, text, options?.Wrapping ?? WordTextWrapping.Square);
        }

        /// <summary>
        /// Adds WordArt: an inline text box with no fill or border whose letters carry text effects.
        /// </summary>
        /// <param name="text">The WordArt text.</param>
        /// <param name="options">Fill, outline, shadow, warp and font settings. Null uses the defaults.</param>
        public WordTextBox AddWordArt(string text, WordArtOptions? options = null) {
            if (text == null) throw new ArgumentNullException(nameof(text));
            WordTextBox box = new WordTextBox(this._document, this, text, WordTextWrapping.InLineWithText);
            box.ApplyWordArt(options ?? new WordArtOptions());
            return box;
        }

        private WordTextBox AddVmlTextBox(string text) {
            OfficeXmlNode host = ParagraphNode;
            OfficeXmlNode picture = host.CreateElement(W, "pict");
            OfficeXmlNode shape = picture.Append(picture.CreateElement(WordXml.V, "shape"));
            shape.SetAttribute("id", "TextBox" + Guid.NewGuid().ToString("N"));
            shape.SetAttribute("style", "mso-wrap-style:square");
            OfficeXmlNode box = shape.Append(shape.CreateElement(WordXml.V, "textbox"));
            OfficeXmlNode content = box.Append(box.CreateElement(W, "txbxContent"));
            OfficeXmlNode paragraph = content.Append(content.CreateElement(W, "p"));
            OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(W, "r"));
            run.Append(run.CreateElement(W, "t")).SetInnerText(text);
            OfficeXmlNode attached = AppendInlineDrawing(picture);
            return new WordTextBox(this, attached.Child(WordXml.V, "shape").Child(WordXml.V, "textbox"));
        }
    }
}
