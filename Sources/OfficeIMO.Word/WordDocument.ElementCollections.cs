using OfficeIMO.Core.Internal;
using OfficeIMO.Word.OpenXml;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// List of all elements in the document from all the sections
        /// </summary>
        public IReadOnlyList<WordElement> Elements {
            get {
                List<WordElement> list = new List<WordElement>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Elements);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// List of all elements in the document from all the sections by their subtype
        /// </summary>
        public IReadOnlyList<WordElement> ElementsByType {
            get {
                List<WordElement> list = new List<WordElement>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.ElementsByType);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// List of all PageBreaks in the document from all the sections
        /// </summary>
        public IReadOnlyList<WordBreak> PageBreaks {
            get {
                List<WordBreak> list = new List<WordBreak>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.PageBreaks);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Collection of all break elements (page, column, or text wrapping) found across the document.
        /// </summary>
        /// <returns>List of <see cref="WordBreak"/> items representing every break instance.</returns>
        public IReadOnlyList<WordBreak> Breaks {
            get {
                List<WordBreak> list = new List<WordBreak>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Breaks);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Collection of all endnotes referenced throughout the document.
        /// </summary>
        /// <returns>List of <see cref="WordEndNote"/> items representing endnote references.</returns>
        public IReadOnlyList<WordEndNote> EndNotes {
            get {
                List<WordEndNote> list = new List<WordEndNote>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.EndNotes);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Collection of all footnotes referenced throughout the document.
        /// </summary>
        /// <returns>List of <see cref="WordFootNote"/> items representing footnote references.</returns>
        public IReadOnlyList<WordFootNote> FootNotes {
            get {
                if (_ownedModel is { } model && !WordOwnedParagraphs.HasFootnotes(model)) return new List<WordFootNote>();
                List<WordFootNote> list;
                using (UseBodySectionSnapshot()) {
                    list = Sections.SelectMany(section => section.FootNotes).ToList();
                }
                if (list.Count == 0 && !WordInlineCollections.Body(this).DescendantElements(excludeUnknownContent: true)
                        .Any(node => node.Is(WordXml.W, "footnoteReference"))) {
                    // Preserve orphan-definition access only when the body stores no references,
                    // including references excluded from the final view by tracked revisions.
                    OfficeXmlNode footnotes = WordPackageView.For(this).Main?.FirstPart(WordPackageView.FootnotesRelationshipType)?.Root ?? default;
                    foreach (OfficeXmlNode note in footnotes.ModelChildren("footnote")) {
                        if (note.HasAttribute(WordXml.W, "type")) continue;
                        OfficeXmlNode paragraph = WordConverterNodes.CreateDetachedParagraph(note);
                        OfficeXmlNode run = paragraph.Append(paragraph.CreateElement(WordXml.W, "r"));
                        run.Append(run.CreateElement(WordXml.W, "rPr"));
                        OfficeXmlNode reference = run.Append(run.CreateElement(WordXml.W, "footnoteReference"));
                        reference.SetAttribute(WordXml.W, "id", note.WAttr("id"));
                        list.Add(new WordFootNote(this, paragraph, run, reference));
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Gets the lists in the document
        /// </summary>
        /// <value>
        /// The lists.
        /// </value>
        public IReadOnlyList<WordList> Lists => WordSection.GetAllDocumentsLists(this);

        /// <summary>
        /// Provides a list of Bookmarks in the document from all the sections
        /// </summary>
        public IReadOnlyList<WordBookmark> Bookmarks {
            get {
                List<WordBookmark> list = new List<WordBookmark>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Bookmarks);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Gets the regions that stay editable while the document is restricted, in the body, headers, footers,
        /// footnotes, endnotes and comments.
        /// </summary>
        public IReadOnlyList<WordEditableRegion> EditableRegions => WordEditableRegion.Collect(this, EnumerateBookmarkStoryRoots());

        /// <summary>
        /// Gets the legacy text, check box and drop-down form fields in the body, headers, footers, footnotes, endnotes and comments.
        /// </summary>
        public IReadOnlyList<WordFormField> FormFields => WordFormField.Collect(this, EnumerateBookmarkStoryRoots());

        /// <summary>Finds a legacy form field by name.</summary>
        /// <param name="name">Field name, compared without regard to case as Word does.</param>
        /// <returns>The first field with the name, or <see langword="null"/>.</returns>
        public WordFormField? GetFormField(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return FormFields.FirstOrDefault(field => string.Equals(field.Name, name, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>Gets the custom XML data parts related to the main document.</summary>
        public IReadOnlyList<WordCustomXmlPart> CustomXmlParts => WordCustomXmlPart.Collect(this);

        /// <summary>Adds a custom XML data part with a new store item identifier.</summary>
        /// <param name="xml">XML of the part. The root element's namespace is recorded as the part's schema reference.</param>
        /// <returns>The added part.</returns>
        /// <exception cref="System.Xml.XmlException">The value is not well-formed XML.</exception>
        public WordCustomXmlPart AddCustomXmlPart(string xml) => WordCustomXmlPart.Add(this, xml);

        /// <summary>Finds a custom XML data part by its store item identifier or by the namespace of its root element.</summary>
        /// <param name="storeItemIdOrNamespace">Store item identifier, with or without braces, or root namespace.</param>
        /// <returns>The first matching part, or <see langword="null"/>.</returns>
        public WordCustomXmlPart? GetCustomXmlPart(string storeItemIdOrNamespace) {
            ArgumentNullException.ThrowIfNull(storeItemIdOrNamespace);
            string key = storeItemIdOrNamespace.Trim();
            string id = key.Trim('{', '}');
            return CustomXmlParts.FirstOrDefault(part => string.Equals(part.StoreItemId?.Trim('{', '}'), id, StringComparison.OrdinalIgnoreCase))
                ?? CustomXmlParts.FirstOrDefault(part => string.Equals(part.RootNamespace, key, StringComparison.Ordinal));
        }

        /// <summary>
        /// Provides a list of all tables within the document from all the sections, excluding nested tables
        /// </summary>
        public IReadOnlyList<WordTable> Tables {
            get {
                return WordSection.GetTablesOfAllSections(this);
            }
        }

        /// <summary>
        /// Provides a list of all watermarks within the document from all the
        /// sections, including watermarks defined in headers.
        /// </summary>
        public IReadOnlyList<WordWatermark> Watermarks {
            get {
                List<WordWatermark> list = new List<WordWatermark>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Watermarks);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Provides a list of all embedded documents within the document.
        /// </summary>
        public IReadOnlyList<WordEmbeddedDocument> EmbeddedDocuments {
            get => WordInlineCollections.Body(this).ModelChildren("altChunk")
                .Select(block => new WordEmbeddedDocument(this, block)).ToList();
        }

        /// <summary>
        /// Provides a list of all tables within the document from all the sections, including nested tables
        /// </summary>
        public IReadOnlyList<WordTable> TablesIncludingNestedTables {
            get {
                List<WordTable> list = new List<WordTable>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.TablesIncludingNestedTables);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Provides a list of paragraphs that contain Image
        /// </summary>
        public IReadOnlyList<WordParagraph> ParagraphsImages {
            get {
                return WordInlineCollections.BodyRuns(this).Where(p => p.IsImage).ToList();
            }
        }

        /// <summary>
        /// Exposes Images in their Image form for easy access (saving, modifying)
        /// </summary>
        public IReadOnlyList<WordImage> Images {
            get {
                return ParagraphsImages
                    .Select(p => p.Image)
                    .Where(image => image != null)
                    .Cast<WordImage>()
                    .ToList();
            }
        }

        /// <summary>
        /// Provides a list of all embedded objects within the document.
        /// </summary>
        public IReadOnlyList<WordEmbeddedObject> EmbeddedObjects {
            get {
                List<WordEmbeddedObject> list = new List<WordEmbeddedObject>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.EmbeddedObjects);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Provides a list of all fields within the document.
        /// </summary>
        public IReadOnlyList<WordField> Fields {
            get {
                List<WordField> list = new List<WordField>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Fields);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Provides a list of the charts in the document body. <see cref="AllCharts"/> also lists header, footer, footnote and endnote charts.
        /// </summary>
        public IReadOnlyList<WordChart> Charts {
            get {
                OfficeXmlNode body = WordFieldInventory.BodyNode(this);
                return body.IsNone ? new List<WordChart>() : CollectCharts(body.Elements());
            }
        }


        /// <summary>
        /// Collection of all hyperlinks in the document.
        /// </summary>
        public IReadOnlyList<WordHyperLink> HyperLinks {
            get {
                List<WordHyperLink> list = new List<WordHyperLink>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.HyperLinks);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Collection of all text boxes in the document.
        /// </summary>
        public IReadOnlyList<WordTextBox> TextBoxes {
            get {
                List<WordTextBox> list = new List<WordTextBox>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.TextBoxes);
                    }
                }
                return list;
            }

        }

        /// <summary>
        /// Collection of all shapes in the document.
        /// </summary>
        public IReadOnlyList<WordShape> Shapes {
            get {
                List<WordShape> list = new List<WordShape>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Shapes);
                    }
                }
                return list;
            }

        }

        /// <summary>
        /// Collection of all SmartArt diagrams in the document.
        /// </summary>
        public IReadOnlyList<WordSmartArt> SmartArts {
            get {
                List<WordSmartArt> list = new List<WordSmartArt>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.SmartArts);
                    }
                }
                return list;
            }

        }

        /// <summary>
        /// Collection of tab character elements in the document.
        /// </summary>
        public IReadOnlyList<WordTabChar> TabChars {
            get {
                List<WordTabChar> list = new List<WordTabChar>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Tabs);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Collection of structured document tags in the document.
        /// </summary>
        public IReadOnlyList<WordStructuredDocumentTag> StructuredDocumentTags {
            get {
                List<WordStructuredDocumentTag> list = new List<WordStructuredDocumentTag>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.StructuredDocumentTags);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Collection of all check boxes in the document.
        /// </summary>
        public IReadOnlyList<WordCheckBox> CheckBoxes {
            get {
                List<WordCheckBox> list = new List<WordCheckBox>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.CheckBoxes);
                    }
                }

                return list;
            }
        }

        /// <summary>
        /// Collection of all date picker controls in the document.
        /// </summary>
        public IReadOnlyList<WordDatePicker> DatePickers {
            get {
                List<WordDatePicker> list = new List<WordDatePicker>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.DatePickers);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Collection of all dropdown list controls in the document.
        /// </summary>
        public IReadOnlyList<WordDropDownList> DropDownLists {
            get {
                List<WordDropDownList> list = new List<WordDropDownList>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.DropDownLists);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Collection of all combo box controls in the document.
        /// </summary>
        public IReadOnlyList<WordComboBox> ComboBoxes {
            get {
                List<WordComboBox> list = new List<WordComboBox>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.ComboBoxes);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Collection of all picture controls in the document.
        /// </summary>
        public IReadOnlyList<WordPictureControl> PictureControls {
            get {
                List<WordPictureControl> list = new List<WordPictureControl>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.PictureControls);
                    }
                }
                return list;
            }
        }

        /// <summary>
        /// Collection of all repeating section controls in the document.
        /// </summary>
        public IReadOnlyList<WordRepeatingSection> RepeatingSections {
            get {
                List<WordRepeatingSection> list = new List<WordRepeatingSection>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.RepeatingSections);
                    }
                }
                return list;
            }
        }
        /// <summary>
        /// Collection of all equations in the document.
        /// </summary>
        public IReadOnlyList<WordEquation> Equations {
            get {
                List<WordEquation> list = new List<WordEquation>();
                using (UseBodySectionSnapshot()) {
                    foreach (var section in this.Sections) {
                        list.AddRange(section.Equations);
                    }
                }

                return list;
            }
        }
    }
}
