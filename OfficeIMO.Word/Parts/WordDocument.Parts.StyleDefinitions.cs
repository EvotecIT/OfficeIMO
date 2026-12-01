using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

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

        private static readonly string[] OverriddenTextStyles = {
            "FootnoteText", "NoList", "FootnoteTextChar", "FootnoteReference", "EndnoteTextChar", "EndnoteText",
            "EndnoteReference", "Footer", "FooterChar", "Header", "HeaderChar"
        };

        /// <summary>Installs the explicitly requested library style definitions and leaves other definitions intact.</summary>
        private static void ApplyLibraryStyleOverrides(OfficeXmlNode styles) {
            var definitions = styles.ModelChildren("style").ToLookup(style => style.WAttr("styleId"), StringComparer.Ordinal);
            foreach (WordTableStyle kind in global::OfficeIMO.Internal.EnumCompat.GetValues<WordTableStyle>()) {
                string id = WordTableStyles.GetStyleId(kind);
                OfficeXmlNode template = WordTableStyles.GetStyleMarkup(kind) is { } markup
                    ? ParseStyleOverride(System.Text.Encoding.UTF8.GetBytes(markup))
                    : WordThemeDefaults.CreateTableStyle(styles, OfficeTheme.Default);
                Replace(id, template);
            }
            foreach (string id in OverriddenTextStyles) {
                Replace(id, ParseStyleOverride(WordEmbeddedMarkup.GetDefaultStyleMarkup(id)));
            }

            void Replace(string id, OfficeXmlNode template) {
                foreach (OfficeXmlNode old in definitions[id]) old.RemoveKeepingLeadingMarkup();
                WordParagraph.InsertBeforeTerminalExtension(styles, template);
            }
        }

        private static OfficeXmlNode ParseStyleOverride(byte[] markup) {
            OfficeXmlTree tree = OfficeXmlTree.Parse(markup, markup.Length, new OfficeXmlNamespaces.Table());
            return new OfficeXmlNode(tree, tree.Root);
        }

        private void ApplyOwnedLoadStyleOverrides(WordPackageModel model) {
            OfficeXmlNode root = model.StylesRoot(create: false);
            if (root.IsNone) {
                // A package without a styles part gets the same complete base as the ordinary creator.
                if (WordOwnedSave.RelatedParts(model, WordPackageView.StylesRelationshipType).Any())
                    throw new InvalidDataException("The styles part has no WordprocessingML styles root.");
                _ = model.StylesRoot(create: true);
                WordPartView part = WordPackageView.For(this).Main!.FirstPart(WordPackageView.StylesRelationshipType)!;
                part.ReplaceContent(WordDefaultPackage.DefaultStylesMarkup);
                root = part.RootNamed(WordXml.W, "styles");
            }
            ApplyLibraryStyleOverrides(root);
            MarkStyleDefinitionsEdited();
        }

        private static void GenerateStyleDefinitionsPart1Content(StyleDefinitionsPart part) {
            using var content = new MemoryStream(WordDefaultPackage.DefaultStylesMarkup, writable: false);
            part.FeedData(content);
        }
    }
}
