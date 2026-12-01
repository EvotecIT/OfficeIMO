using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.OpenXml;
using Style = DocumentFormat.OpenXml.Wordprocessing.Style;

namespace OfficeIMO.Word {
    // Generates the style definitions part.
    public partial class WordDocument {
        internal OfficeXmlNode GetStyleDefinitionsRoot(bool create = false) {
            if (create && IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
            if (create && FileOpenAccess == FileAccess.Read) throw new InvalidOperationException("A read-only document's styles cannot be changed.");
            if ((_ownedModel ?? DisposedReadModel) is { } model) {
                OfficeXmlNode root = model.StylesRoot(create);
                if (root.Tree is { } tree && WordOwnedSave.RelatedParts(model, WordPackageView.StylesRelationshipType).FirstOrDefault() is { } path)
                    RegisterRunningStory(path, tree);
                return root;
            }

            MainDocumentPart? main = _wordprocessingDocumentValue?.MainDocumentPart;
            StyleDefinitionsPart? part = main?.StyleDefinitionsPart;
            if (create) {
                if (main == null) throw new InvalidOperationException("The document has no main part.");
                part ??= main.AddNewPart<StyleDefinitionsPart>();
                part.Styles ??= new Styles();
            }
            return OfficeXmlNode.FromSdk(part?.Styles);
        }

        internal OfficeXmlNode GetStyleNumberingRoot(bool create) {
            if (_ownedModel is { } model) return model.NumberingRoot(create);

            MainDocumentPart? main = _wordprocessingDocumentValue?.MainDocumentPart;
            NumberingDefinitionsPart? part = main?.NumberingDefinitionsPart;
            if (create) {
                if (main == null) throw new InvalidOperationException("The document has no main part.");
                part ??= main.AddNewPart<NumberingDefinitionsPart>();
                part.Numbering ??= new Numbering();
            }
            return OfficeXmlNode.FromSdk(part?.Numbering);
        }

        private static void AddTableStyles(Styles styles, bool overrideExisting) {
            var listOfTableStyles = global::OfficeIMO.Internal.EnumCompat.GetValues<WordTableStyle>();
            foreach (var style in listOfTableStyles) {
                string? styleId = WordTableStyles.GetStyleId(style);
                var existing = styles.OfType<Style>().FirstOrDefault(s => s.StyleId?.Value == styleId);
                if (existing == null) {
                    styles.Append(WordTableStyles.GetStyleDefinition(style));
                } else if (overrideExisting) {
                    existing.Remove();
                    styles.Append(WordTableStyles.GetStyleDefinition(style));
                }
            }
        }

        /// <summary>
        /// Applies explicitly requested library style overrides to a loaded document.
        /// </summary>
        /// <param name="styleDefinitionsPart">The style definitions part to update.</param>
        /// <param name="overrideExisting">When <c>true</c>, existing styles are replaced with the library versions.</param>
        private static void AddStyleDefinitions(StyleDefinitionsPart styleDefinitionsPart, bool overrideExisting) {
            var styles = styleDefinitionsPart.Styles ??= new Styles();
            if (overrideExisting) {
                AddTableStyles(styles, overrideExisting: true);
            }

            FindMissingStyleDefinitions(styleDefinitionsPart, overrideExisting);

            // Persist changes into the part DOM immediately to ensure subsequent callers
            // reading Styles from a different object graph see updated content.
            styleDefinitionsPart.Styles?.Save();
        }

        internal static void FindMissingStyleDefinitions(StyleDefinitionsPart styleDefinitionsPart, bool overrideExisting) {
            var footNoteText = false;
            var noList = false;
            var footNoteTextChar = false;
            var footnoteReference = false;
            var endnoteText = false;
            var endNoteTextChar = false;
            var endNoteReference = false;
            var footerChar = false;
            var footer = false;
            var headerChar = false;
            var header = false;

            if (styleDefinitionsPart.Styles != null) {
                var styles = styleDefinitionsPart.Styles.OfType<Style>().ToArray();
                foreach (var styleDefinition in styles) {
                    if (styleDefinition.StyleId == "FootnoteText") {
                        footNoteText = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "FootnoteTextChar") {
                        footNoteTextChar = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "FootnoteReference") {
                        footnoteReference = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "EndnoteText") {
                        endnoteText = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "EndnoteTextChar") {
                        endNoteTextChar = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "EndnoteReference") {
                        endNoteReference = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "NoList") {
                        noList = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "FooterChar") {
                        footerChar = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "Footer") {
                        footer = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "HeaderChar") {
                        headerChar = true;
                        if (overrideExisting) styleDefinition.Remove();
                    } else if (styleDefinition.StyleId == "Header") {
                        header = true;
                        if (overrideExisting) styleDefinition.Remove();
                    }
                }
                if (!footNoteText || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleFootnoteText());
                }
                if (!noList || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleNoList());
                }
                if (!footNoteTextChar || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleFootNoteTextChar());
                }
                if (!footnoteReference || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleFootNoteReference());
                }
                if (!endNoteTextChar || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleEndNoteTextChar());
                }
                if (!endnoteText || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleEndNoteText());
                }
                if (!endNoteReference || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleEndNoteReference());
                }
                if (!footer || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleFooter());
                }
                if (!footerChar || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleFooterChar());
                }
                if (!header || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleHeader());
                }
                if (!headerChar || overrideExisting) {
                    styleDefinitionsPart.Styles.Append(GenerateStyleHeaderChar());
                }
            }
        }

        private static void GenerateStyleDefinitionsPart1Content(StyleDefinitionsPart part) {
            using var content = new MemoryStream(WordDefaultPackage.DefaultStylesMarkup, writable: false);
            part.FeedData(content);
        }

        private static Style GenerateStyleNoList() => WordEmbeddedMarkup.CreateDefaultStyleElement("NoList", xml => new Style(xml));

        private static Style GenerateStyleHeader() => WordEmbeddedMarkup.CreateDefaultStyleElement("Header", xml => new Style(xml));

        private static Style GenerateStyleHeaderChar() => WordEmbeddedMarkup.CreateDefaultStyleElement("HeaderChar", xml => new Style(xml));

        private static Style GenerateStyleFooter() => WordEmbeddedMarkup.CreateDefaultStyleElement("Footer", xml => new Style(xml));

        private static Style GenerateStyleFooterChar() => WordEmbeddedMarkup.CreateDefaultStyleElement("FooterChar", xml => new Style(xml));

        private static Style GenerateStyleFootnoteText() => WordEmbeddedMarkup.CreateDefaultStyleElement("FootnoteText", xml => new Style(xml));

        private static Style GenerateStyleFootNoteTextChar() => WordEmbeddedMarkup.CreateDefaultStyleElement("FootnoteTextChar", xml => new Style(xml));

        private static Style GenerateStyleFootNoteReference() => WordEmbeddedMarkup.CreateDefaultStyleElement("FootnoteReference", xml => new Style(xml));

        private static Style GenerateStyleEndNoteText() => WordEmbeddedMarkup.CreateDefaultStyleElement("EndnoteText", xml => new Style(xml));

        private static Style GenerateStyleEndNoteTextChar() => WordEmbeddedMarkup.CreateDefaultStyleElement("EndnoteTextChar", xml => new Style(xml));

        private static Style GenerateStyleEndNoteReference() => WordEmbeddedMarkup.CreateDefaultStyleElement("EndnoteReference", xml => new Style(xml));
    }
}
