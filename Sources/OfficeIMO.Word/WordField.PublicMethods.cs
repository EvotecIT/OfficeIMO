using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    // Provides public methods for field manipulation.
    [PowerForge.Fluent.Fluent, PowerForge.Fluent.FluentScope]
    public partial class WordField {
        /// <summary>
        /// Inserts a field into the specified paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph to add the field to.</param>
        /// <param name="wordFieldType">Type of the field.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Whether to use advanced field representation.</param>
        /// <param name="parameters">Additional switch parameters.</param>
        /// <returns>
        /// The created field. <see cref="UpdateField"/> is set only when Word would otherwise keep showing the placeholder
        /// result, because Word asks a question each time it opens a file with a field marked for update.
        /// Saving fills in a field that shows a document property or variable and clears that mark once the property is set.
        /// </returns>
        public static WordField AddField(WordParagraph paragraph, WordFieldType wordFieldType, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false, List<string>? parameters = null) {
            OfficeXmlNode parent = paragraph.EditParagraphForField();
            string instruction = GenerateField(wordFieldType, wordFieldFormat, customFormat, parameters);
            string? mergeName = wordFieldType == WordFieldType.MergeField ? MergeFieldName.Match(instruction).Groups[1].Value.Trim('"') : null;
            // An unmerged MERGEFIELD shows its name in guillemets, as in Word.
            string text = string.IsNullOrEmpty(mergeName) ? WordFieldUpdater.PlaceholderText(wordFieldType) : "«" + mergeName + "»";
            WordField field;
            if (advanced) {
                var runs = new List<OfficeXmlNode>(5) {
                    AppendMarkerRun(parent, "begin"),
                    AppendTextRun(parent, "instrText", instruction, preserveSpace: true),
                    AppendMarkerRun(parent, "separate"),
                    AppendTextRun(parent, "t", text, preserveSpace: false),
                    AppendMarkerRun(parent, "end")
                };
                field = new WordField(paragraph._document, parent, default, runs);
            } else {
                OfficeXmlNode simpleField = parent.CreateElement(W, "fldSimple");
                simpleField.SetAttribute(W, "instr", instruction);
                AppendTextRun(simpleField, "t", text, preserveSpace: false);
                field = new WordField(paragraph._document, parent, parent.Append(simpleField));
            }

            if (parent.Tree != null && paragraph._document._ownedModel is { } model && ReferenceEquals(model.Document, parent.Tree))
                model.NoteBodyFieldAdded();
            paragraph.RememberAuthoredField(field);
            field._authoringParagraph = paragraph;
            if (string.IsNullOrEmpty(mergeName) && !IsRefreshedOnOpen(wordFieldType, parent)) {
                field.SetFlag("dirty", WordFieldUpdater.PlaceholderMark);
                if (WordFieldUpdater.ShowsDocumentProperty(wordFieldType)) paragraph._document.RememberPropertyField();
            }
            return field;
        }

        // The whole first argument, quoted or up to the next space or switch.
        private static readonly System.Text.RegularExpressions.Regex MergeFieldName = new(@"^\s*MERGEFIELD\s+(""[^""]+""|[^\s""\\]+)");

        /// <summary>Whether Word calculates the field each time it opens the document, without being asked to.</summary>
        private static bool IsRefreshedOnOpen(WordFieldType type, OfficeXmlNode parent) {
            switch (type) {
                case WordFieldType.Date:
                case WordFieldType.Time:
                case WordFieldType.AutoNum:
                case WordFieldType.AutoNumLgl:
                case WordFieldType.AutoNumOut:
                case WordFieldType.ListNum:
                case WordFieldType.Symbol:
                    return true;
                // Word lays out headers and footers for each page. In the body it keeps the stored result of these.
                case WordFieldType.Page:
                case WordFieldType.NumPages:
                case WordFieldType.PageRef:
                case WordFieldType.Section:
                case WordFieldType.SectionPages:
                case WordFieldType.StyleRef:
                    OfficeXmlNode root = parent;
                    while (root.Parent.Exists) root = root.Parent;
                    return root.Is(W, "hdr") || root.Is(W, "ftr");
                default:
                    return false;
            }
        }

        /// <summary>
        /// Inserts a field represented by a <see cref="WordFieldCode"/> into the specified paragraph.
        /// </summary>
        /// <param name="paragraph">Paragraph to add the field to.</param>
        /// <param name="fieldCode">Field code instance describing instructions and switches.</param>
        /// <param name="wordFieldFormat">Optional field format.</param>
        /// <param name="customFormat">Custom format string for date or time fields.</param>
        /// <param name="advanced">Whether to use advanced field representation.</param>
        /// <returns>The created field.</returns>
        public static WordField AddField(WordParagraph paragraph, WordFieldCode fieldCode, WordFieldFormat? wordFieldFormat = null, string? customFormat = null, bool advanced = false) {
            ArgumentNullException.ThrowIfNull(fieldCode);

            var parameters = fieldCode.GetParameters();
            return AddField(paragraph, fieldCode.FieldType, wordFieldFormat, customFormat, advanced, parameters);
        }

        /// <summary>
        /// Inserts a field constructed using <see cref="WordFieldBuilder"/>.
        /// </summary>
        /// <param name="paragraph">Paragraph to add the field to.</param>
        /// <param name="builder">Field builder instance.</param>
        /// <param name="advanced">Whether to use advanced field representation.</param>
        /// <returns>The created field.</returns>
        public static WordField AddField(WordParagraph paragraph, WordFieldBuilder builder, bool advanced = false) {
            ArgumentNullException.ThrowIfNull(builder);

            var parameters = builder.GetParameters();
            return AddField(paragraph, builder.FieldType, builder.Format, builder.CustomFormat, advanced, parameters);
        }

        /// <summary>
        /// Deletes all runs and simple field elements associated with this field.
        /// </summary>
        public void Remove() {
            ResolveNodes()?.MarkChanged();
            foreach (OfficeXmlNode run in _runs) run.Remove();
            if (_simpleField.Exists) _simpleField.Remove();
        }
    }
}
