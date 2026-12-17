using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Adds a caption to a table, picture or equation: a paragraph in the built-in Caption style with the label, a
        /// <c>SEQ</c> field numbering the caption and the caption text. With
        /// <see cref="WordCaptionOptions.ChapterHeadingLevel"/>, a <c>STYLEREF</c> field adds the chapter number and the
        /// numbering restarts in each chapter, as Word's chapter numbering does.
        /// </summary>
        /// <param name="target">A <see cref="WordTable"/>, <see cref="WordImage"/>, <see cref="WordEquation"/>, or a
        /// <see cref="WordParagraph"/> holding the item, in the document body.</param>
        /// <param name="options">The label, text, position and chapter numbering. Defaults depend on the target.</param>
        /// <returns>The caption paragraph. Its number is already computed; field updates and lists of figures read it
        /// like captions Word inserts.</returns>
        public WordParagraph AddCaption(WordElement target, WordCaptionOptions? options = null) {
            ArgumentNullException.ThrowIfNull(target);
            options ??= new WordCaptionOptions();
            if (options.Position is not (null or WordCaptionPosition.Above or WordCaptionPosition.Below)) {
                throw new ArgumentOutOfRangeException(nameof(options), options.Position, "Caption position must be Above or Below.");
            }
            if (options.ChapterHeadingLevel is < 1 or > 9) {
                throw new ArgumentOutOfRangeException(nameof(options), options.ChapterHeadingLevel, "ChapterHeadingLevel must be from 1 to 9.");
            }

            if (_ownedModel is { } model) WordOwnedEdits.PrepareBodyEdit(model);
            (OfficeXmlNode anchor, string defaultLabel, WordCaptionPosition defaultPosition) = target switch {
                WordTable table => (table.TableNode, "Table", WordCaptionPosition.Above),
                WordImage image => (image.OccurrenceNode.AncestorOrSelf(WordXml.W, "p"), "Figure", WordCaptionPosition.Below),
                WordEquation equation => (equation.Paragraph.ParagraphNode, "Equation", WordCaptionPosition.Below),
                WordParagraph paragraph => (paragraph.ParagraphNode, "Figure", WordCaptionPosition.Below),
                _ => throw new ArgumentException("Captions can be added to tables, pictures, equations and paragraphs.", nameof(target))
            };
            OfficeXmlNode body = WordFieldInventory.BodyNode(this);
            if (anchor.IsNone || body.IsNone || !anchor.IsInside(body)) {
                throw new ArgumentException("The caption target must be in the body of this document.", nameof(target));
            }

            string label = string.IsNullOrWhiteSpace(options.Label) ? defaultLabel : options.Label!.Trim();
            string sequence = string.Concat(label.Select(character => char.IsWhiteSpace(character) ? '_' : character));
            int? chapterLevel = options.ChapterHeadingLevel;
            string chapterSwitch = chapterLevel is int level ? @" \s " + level.ToString(CultureInfo.InvariantCulture) : string.Empty;

            OfficeXmlNode caption = anchor.Parent.CreateElement(WordXml.W, "p");
            OfficeXmlNode properties = caption.Append(caption.CreateElement(WordXml.W, "pPr"));
            OfficeXmlNode style = properties.Append(properties.CreateElement(WordXml.W, "pStyle"));
            style.SetAttribute(WordXml.W, "val", WordInlineStyles.Use(this, "Caption"));
            AppendCaptionText(caption, label + " ");
            var fields = new List<OfficeXmlNode>();
            if (chapterLevel.HasValue) {
                fields.Add(AppendCaptionField(caption, " STYLEREF " + chapterLevel.Value.ToString(CultureInfo.InvariantCulture) + @" \s ", string.Empty));
                AppendCaptionText(caption, options.ChapterSeparator ?? string.Empty);
            }
            fields.Add(AppendCaptionField(caption, " SEQ " + sequence + @" \* ARABIC" + chapterSwitch + " ", "1"));
            if (!string.IsNullOrEmpty(options.Text)) AppendCaptionText(caption, (options.TextSeparator ?? string.Empty) + options.Text);

            WordCaptionPosition position = options.Position ?? defaultPosition;
            anchor.Parent.InsertBefore(caption, position == WordCaptionPosition.Below ? anchor.NextSibling : anchor);
            _ownedModel?.MarkChanged();
            WordFieldUpdater.UpdateInsertedFields(this, fields);
            WordParagraph result = WordParagraph.Wrap(this, caption);
            result.RefreshParent();
            return result;
        }

        private static void AppendCaptionText(OfficeXmlNode paragraph, string text) {
            if (text.Length == 0) return;
            OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(WordXml.W, "r"));
            OfficeXmlNode node = run.Append(run.CreateElement(WordXml.W, "t"));
            node.SetInnerText(text);
            node.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
        }

        /// <summary>Appends a complex field with a placeholder result and returns its begin run.</summary>
        private static OfficeXmlNode AppendCaptionField(OfficeXmlNode paragraph, string instruction, string placeholder) {
            OfficeXmlNode begin = AppendMarker("begin");
            OfficeXmlNode instructionRun = paragraph.Append(paragraph.CreateElement(WordXml.W, "r"));
            OfficeXmlNode instructionText = instructionRun.Append(instructionRun.CreateElement(WordXml.W, "instrText"));
            instructionText.SetInnerText(instruction);
            instructionText.SetAttribute(OfficeXmlNamespaces.Xml, "space", "preserve");
            AppendMarker("separate");
            AppendCaptionText(paragraph, placeholder);
            AppendMarker("end");
            return begin;

            OfficeXmlNode AppendMarker(string type) {
                OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(WordXml.W, "r"));
                OfficeXmlNode marker = run.Append(run.CreateElement(WordXml.W, "fldChar"));
                marker.SetAttribute(WordXml.W, "fldCharType", type);
                return run;
            }
        }
    }
}
