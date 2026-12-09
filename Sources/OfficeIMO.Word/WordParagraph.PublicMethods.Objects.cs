using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;
using System.Reflection;
using System.Xml.Linq;

namespace OfficeIMO.Word {
    // Contains public methods for editing paragraphs.
    public partial class WordParagraph {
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
        /// Embeds an object with a preview image.
        /// </summary>
        /// <param name="filePath">Path to the object file.</param>
        /// <param name="imageFilePath">Preview image path.</param>
        /// <param name="width">Optional physical width; defaults to 64.8 points.</param>
        /// <param name="height">Optional physical height; defaults to 64.8 points.</param>
        /// <returns>The created embedded object.</returns>
        public WordEmbeddedObject AddEmbeddedObject(string filePath, string imageFilePath, global::OfficeIMO.OfficeLength? width = null, global::OfficeIMO.OfficeLength? height = null) {
            var wordEmbeddedObject = new WordEmbeddedObject(this, this._document, filePath, imageFilePath, "", width, height);
            return wordEmbeddedObject;
        }

        /// <summary>
        /// Embeds an object with custom options.
        /// </summary>
        /// <param name="filePath">Path to the object file.</param>
        /// <param name="options">Embedding options.</param>
        /// <returns>The created embedded object.</returns>
        public WordEmbeddedObject AddEmbeddedObject(string filePath, WordEmbeddedObjectOptions options) {
            var wordEmbeddedObject = new WordEmbeddedObject(this, this._document, filePath, options);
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
        [PowerForge.Fluent.FluentScope]
        public WordChart AddChart(string title = "", bool roundedCorners = false, OfficeLength? width = null, OfficeLength? height = null) {
            var paragraph = this.AddParagraph();
            var chartInstance = new WordChart(this._document, paragraph, title, roundedCorners, width, height);
            return chartInstance;
        }

        /// <summary>
        /// Creates a chart ready for combining bar and line series.
        /// Use <see cref="WordChart.AddCategories"/> to supply category labels
        /// and then call <see cref="WordChart.AddBar{T}(string,IEnumerable{T},OfficeIMO.OfficeColor)"/> or
        /// <see cref="WordChart.AddLine"/> to add data. <c>AddCategories</c> must be called before adding any
        /// series so that both chart types share the same axes.
        /// </summary>
        public WordChart AddComboChart(string title = "", bool roundedCorners = false, OfficeLength? width = null, OfficeLength? height = null) {
            return AddChart(title, roundedCorners, width, height);
        }

        /// <summary>
        /// Inserts a SmartArt diagram at the current position.
        /// </summary>
        /// <param name="type">Layout of SmartArt to create.</param>
        /// <returns>The created <see cref="WordSmartArt"/>.</returns>
        [PowerForge.Fluent.FluentScope]
        public WordSmartArt AddSmartArt(WordSmartArtType type) {
            var paragraph = this.AddParagraph();
            return new WordSmartArt(this._document, paragraph, type);
        }

        /// <summary>
        /// Add a foot note for the current paragraph.
        /// </summary>
        /// <param name="text">The text of the note.</param>
        /// <returns>The footnote.</returns>
        /// <exception cref="InvalidOperationException">The paragraph is in a header or footer.</exception>
        public WordFootNote AddFootNote(string text) {
            if (_document._ownedModel != null && WordOwnedParagraphs.IsRunningStory(_ownedTree))
                throw new InvalidOperationException("Footnotes cannot be added to header or footer paragraphs.");
            var footerWordParagraph = new WordParagraph(this._document, true, true) {
                Text = text
            };

            var wordFootNote = WordFootNote.AddFootNote(this._document, this, footerWordParagraph);
            return wordFootNote;
        }

        /// <summary>
        /// Add an end note to the document for this paragraph.
        /// </summary>
        /// <param name="text">The text of the end note.</param>
        /// <returns>The end note.</returns>
        public WordEndNote AddEndNote(string text) {
            var endNoteWordParagraph = new WordParagraph(this._document, true, true);
            endNoteWordParagraph.Text = text;

            var wordEndNote = WordEndNote.AddEndNote(this._document, this, endNoteWordParagraph);
            return wordEndNote;

        }

        /// <summary>
        /// Add a text box to the document.
        /// </summary>
        /// <param name="text">The text inside the text box.</param>
        /// <param name="wrapTextImage">The text image wrapping settings.</param>
        [PowerForge.Fluent.FluentScope]
        public WordTextBox AddTextBox(string text, WordImageTextWrapping wrapTextImage) {
            WordTextBox wordTextBox = new WordTextBox(this._document, this, text, wrapTextImage);
            return wordTextBox;
        }

        /// <summary>
        /// Adds WordArt: an inline text box with no fill or border whose letters carry text effects.
        /// </summary>
        /// <param name="text">The WordArt text.</param>
        /// <param name="options">Fill, outline, shadow, warp and font settings. Null uses the defaults.</param>
        public WordTextBox AddWordArt(string text, WordArtOptions? options = null) {
            if (text == null) throw new ArgumentNullException(nameof(text));
            WordTextBox box = new WordTextBox(this._document, this, text, WordImageTextWrapping.InLineWithText);
            box.ApplyWordArt(options ?? new WordArtOptions());
            return box;
        }

        /// <summary>
        /// Adds a legacy VML text box to the paragraph.
        /// </summary>
        public WordTextBox AddTextBoxVml(string text) {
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
