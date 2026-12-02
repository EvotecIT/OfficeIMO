using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Word {
    /// <summary>
    /// Imports the body of one Word package into another, reconciling styles, numbering, stories and identifiers.
    /// </summary>
    internal sealed partial class WordDocumentMerge {
        private readonly WordDocument _destination;
        private readonly MainDocumentPart? _sourceMain;
        private readonly WordPartView _sourceView;
        private readonly MainDocumentPart? _destinationMain;
        private readonly WordPartView _destinationView;
        private readonly bool _owned;
        private readonly WordDocumentMergeOptions _options;
        private readonly Dictionary<OpenXmlPart, OpenXmlPart> _partMap = new();
        private readonly Dictionary<string, string> _ownedPartMap = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<string> _ownedImportedStories = new();
        private readonly Dictionary<(string Source, string Destination), Dictionary<string, string>> _relationshipMaps = new();

        /// <summary>Merges between two documents held by OfficeIMO's own package.</summary>
        internal WordDocumentMerge(WordDocument destination, WordPartView sourceView, WordPartView destinationView, WordDocumentMergeOptions options) {
            _destination = destination;
            _sourceView = sourceView;
            _destinationView = destinationView;
            _options = options;
            _owned = true;
        }

        internal WordDocumentMerge(WordDocument destination, WordPartView sourceView, MainDocumentPart sourceMain,
            MainDocumentPart destinationMain, WordDocumentMergeOptions options) {
            _destination = destination;
            _sourceView = sourceView;
            _sourceMain = sourceMain;
            _destinationMain = destinationMain;
            _destinationView = WordPackageView.For(destination).Main!;
            _options = options;
        }

        internal void Append(OfficeXmlNode sourceBody, OfficeXmlNode destinationBody) {
            // Identifiers already in use are captured before anything is imported.
            var identifiers = new DestinationIdentifiers(WordPackageView.For(_destination).Main!);

            OfficeXmlNode staging = _owned
                ? StageOwnedBody(sourceBody, destinationBody, out OfficeXmlNode sourceSection)
                : StageSdkBody((Body)sourceBody.SdkElement!, out sourceSection);

            if (_options.SectionMode == WordMergeSectionMode.UseDestinationSections) {
                RemoveSectionBreaks(staging);
                sourceSection = default;
            } else if (sourceSection.IsNone) {
                sourceSection = destinationBody.CreateElement(W, "sectPr");
            }

            PlanStyles(_sourceView.FirstPart(WordPackageView.StylesRelationshipType)?.Root ?? default);
            ImportNumbering(_sourceView.FirstPart(WordPackageView.NumberingRelationshipType)?.Root ?? default);
            CommitStyles();

            List<OfficeXmlNode> notes = ImportNotes(staging);
            List<OfficeXmlNode> comments = ImportComments(new[] { staging }.Concat(notes));

            RemapRelationshipIds(staging, _sourceView, _destinationView);
            if (sourceSection.Exists) RemapRelationshipIds(sourceSection, _sourceView, _destinationView);

            var roots = new List<OfficeXmlNode> { staging };
            roots.AddRange(notes);
            roots.AddRange(comments);
            roots.AddRange(_owned ? OwnedImportedHeaderFooterRoots() : GetImportedHeaderFooterRoots().Select(static root => OfficeXmlNode.FromSdk(root)));

            foreach (OfficeXmlNode root in roots) {
                RemapStyleReferences(root);
                RemapNumberingReferences(root);
                _destination.AssignNewSdtIds(root);
                WordDrawingIdAllocator.Reassign(_destination, root);
            }

            ApplyImplicitDefaultStyles(roots);
            RemapBookmarks(roots, identifiers);
            Dictionary<string, string> paragraphIds = RemapParagraphIds(roots, identifiers);
            ImportCommentExtensions(comments, paragraphIds);
            if (_owned) OwnedMergeImportedNamespaces();
            else MergeImportedNamespaces();

            if (sourceSection.Exists && HasBodyContent(destinationBody)) {
                OfficeXmlNode first = WordFieldInventory.EnumerateFieldContent(staging).FirstOrDefault(node => node.Is(W, "sectPr"));
                if (first.IsNone) first = sourceSection;
                if (_owned) OwnedPreventDestinationHeaderFooterInheritance(destinationBody, first);
                else PreventDestinationHeaderFooterInheritance((Body)destinationBody.SdkElement!, (SectionProperties)first.SdkElement!);
            }
            PlaceContent(destinationBody, staging, sourceSection);
            _destination.MarkTableNormalizationRequired();
            _destination.InvalidateIdentifierState();
        }

        /// <summary>
        /// Imported elements can carry attributes from newer Word namespaces (w14, w15, ...) that the source part
        /// declared as ignorable. The destination parts receive the same declarations so the markup stays valid.
        /// </summary>
        /// <summary>Copies the source body blocks, with the comments and instructions between them, and takes out its closing section.</summary>
        private static OfficeXmlNode StageOwnedBody(OfficeXmlNode sourceBody, OfficeXmlNode destinationBody, out OfficeXmlNode sourceSection) {
            OfficeXmlTree tree = destinationBody.Tree!;
            byte[] markup = sourceBody.OuterXmlPreservingMarkup();
            OfficeXmlTree parsed = OfficeXmlTree.Parse(markup, markup.Length, tree.Namespaces);
            var staging = new OfficeXmlNode(tree, tree.ImportFragment(parsed, parsed.Root));

            List<OfficeXmlNode> sourceElements = sourceBody.Elements().ToList();
            List<OfficeXmlNode> staged = staging.Elements().ToList();
            sourceSection = default;
            for (int index = 0; index < staged.Count; index++) {
                if (staged[index].Is(W, "sectPr")) {
                    staged[index].RemoveKeepingLeadingMarkup();
                    sourceSection = staged[index];
                } else if (index < sourceElements.Count) {
                    WordTable.CopyGridNormalizationState(sourceElements[index], staged[index]);
                }
            }
            return staging;
        }

        private static OfficeXmlNode StageSdkBody(Body sourceBody, out OfficeXmlNode sourceSection) {
            var staging = new Body();
            foreach (OpenXmlElement element in sourceBody.ChildElements) {
                if (element is not SectionProperties) {
                    OpenXmlElement clone = element.CloneNode(true);
                    WordTable.CopyGridNormalizationState(OfficeXmlNode.FromSdk(element), OfficeXmlNode.FromSdk(clone));
                    staging.Append(clone);
                }
            }
            sourceSection = OfficeXmlNode.FromSdk(sourceBody.Elements<SectionProperties>().LastOrDefault()?.CloneNode(true));
            return OfficeXmlNode.FromSdk(staging);
        }

        private OfficeXmlNode EnsureDestinationStyles() {
            if (_owned) return _destination.GetStyleDefinitionsRoot(create: true);
            StyleDefinitionsPart part = _destinationMain!.StyleDefinitionsPart ?? _destinationMain!.AddNewPart<StyleDefinitionsPart>();
            part.Styles ??= new Styles();
            return OfficeXmlNode.FromSdk(part.Styles);
        }

        private void MergeImportedNamespaces() {
            MergeNamespaces(_sourceMain!.Document, _destinationMain!.Document);
            MergeNamespaces(_sourceMain!.StyleDefinitionsPart?.Styles, _destinationMain.StyleDefinitionsPart?.Styles);
            MergeNamespaces(_sourceMain!.NumberingDefinitionsPart?.Numbering, _destinationMain.NumberingDefinitionsPart?.Numbering);
            MergeNamespaces(_sourceMain!.FootnotesPart?.Footnotes, _destinationMain.FootnotesPart?.Footnotes);
            MergeNamespaces(_sourceMain!.EndnotesPart?.Endnotes, _destinationMain.EndnotesPart?.Endnotes);
            MergeNamespaces(_sourceMain!.WordprocessingCommentsPart?.Comments, _destinationMain.WordprocessingCommentsPart?.Comments);
            MergeNamespaces(_sourceMain!.WordprocessingCommentsExPart?.CommentsEx, _destinationMain.WordprocessingCommentsExPart?.CommentsEx);
        }

        internal static void MergeNamespaces(OpenXmlPartRootElement? source, OpenXmlPartRootElement? destination) {
            if (source == null || destination == null) {
                return;
            }

            HashSet<string> declared = MergeNamespaceDeclarations(source, destination);

            string? sourceIgnorable = source.MCAttributes?.Ignorable?.Value;
            if (string.IsNullOrWhiteSpace(sourceIgnorable)) {
                return;
            }

            var ignorable = (destination.MCAttributes?.Ignorable?.Value ?? string.Empty)
                .Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)
                .ToList();
            bool changed = false;
            foreach (string prefix in sourceIgnorable!.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) {
                if (!ignorable.Contains(prefix) && declared.Contains(prefix)) {
                    ignorable.Add(prefix);
                    changed = true;
                }
            }

            if (changed) {
                destination.MCAttributes ??= new MarkupCompatibilityAttributes();
                destination.MCAttributes.Ignorable = string.Join(" ", ignorable);
            }
        }

        private static void MergeNamespaceDeclarations(OfficeXmlNode source, OfficeXmlNode destination) {
            if (source.SdkElement is OpenXmlElement sourceElement && destination.SdkElement is OpenXmlElement destinationElement)
                MergeNamespaceDeclarations(sourceElement, destinationElement);
            else
                DeclareOwnedNamespaces(source, destination);
        }

        private static HashSet<string> MergeNamespaceDeclarations(OpenXmlElement source, OpenXmlElement destination) {
            var declared = new HashSet<string>(destination.NamespaceDeclarations.Select(declaration => declaration.Key), StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> declaration in source.NamespaceDeclarations) {
                if (declared.Add(declaration.Key)) destination.AddNamespaceDeclaration(declaration.Key, declaration.Value);
            }
            return declared;
        }

        private static void RemoveSectionBreaks(OfficeXmlNode root) {
            foreach (OfficeXmlNode section in EnumerateImportedReferences(root)
                .Where(node => node.Is(W, "sectPr") && node.Parent.Is(W, "pPr")).ToArray())
                section.Remove();
        }

        private static bool HasBodyContent(OfficeXmlNode body) =>
            body.Elements().Any(node => !node.Is(W, "sectPr") && node.LocalName != "extLst");

        // A package import copies the markup for every reader. Resolve references in both compatibility
        // branches so a reader that uses the fallback can still use the imported definitions.
        private static IEnumerable<OfficeXmlNode> EnumerateImportedReferences(OfficeXmlNode root) =>
            WordFieldInventory.EnumerateFieldContent(root, reserveInactiveCompatibilityIds: true);

        /// <summary>Appends the staged blocks and keeps the source and destination sections distinct.</summary>
        private static void PlaceContent(OfficeXmlNode body, OfficeXmlNode staging, OfficeXmlNode sourceSection) {
            OfficeXmlNode closing = body.WElements("sectPr").LastOrDefault();
            if (closing.Exists) closing.Remove();
            // Detach the terminal markup once so appending the body blocks does not rescan the growing body.
            List<OfficeXmlNode>? terminal = DetachExtensions(body);
            try {
                List<OfficeXmlNode>? imported = DetachExtensions(staging);
                if (sourceSection.Exists) {
                    if (HasBodyContent(body)) AttachSectionBreak(body, closing.Exists ? closing : body.CreateElement(W, "sectPr"));
                    closing = sourceSection;
                }
                // The staged package content includes comments and processing instructions as well as elements.
                if (staging.SdkElement is Body sdkStaging) {
                    while (sdkStaging.FirstChild is OpenXmlElement child) {
                        child.Remove();
                        body.Append(OfficeXmlNode.FromSdk(child));
                    }
                } else {
                    OfficeXmlTree tree = staging.Tree!;
                    while (staging.FirstChild is { Exists: true } child) tree.MoveWithLeadingMarkup(child.Node, body.Node);
                }
                if (closing.Exists) body.Append(closing);
                AppendExtensions(body, imported);
            } finally {
                AppendExtensions(body, terminal);
            }

            static List<OfficeXmlNode>? DetachExtensions(OfficeXmlNode parent) {
                OfficeXmlNode child = WordTableXml.TerminalExtension(parent);
                if (child.IsNone) return null;
                var extensions = new List<OfficeXmlNode>();
                while (child.Exists) {
                    OfficeXmlNode next = child.NextSibling;
                    child.Remove();
                    extensions.Add(child);
                    child = next;
                }
                return extensions;
            }

            static void AppendExtensions(OfficeXmlNode body, List<OfficeXmlNode>? extensions) {
                if (extensions == null) return;
                foreach (OfficeXmlNode element in extensions) body.Append(element);
            }
        }

        private void PreventDestinationHeaderFooterInheritance(Body destinationBody, SectionProperties firstSourceSection) {
            foreach (HeaderFooterValues type in new[] { HeaderFooterValues.Default, HeaderFooterValues.Even, HeaderFooterValues.First }) {
                if (destinationBody.Descendants<HeaderReference>().Any(x => x.Type?.Value == type)
                    && !firstSourceSection.Elements<HeaderReference>().Any(x => x.Type?.Value == type)) {
                    HeaderPart header = _destinationMain!.AddNewPart<HeaderPart>();
                    header.Header = new Header(new Paragraph());
                    var reference = new HeaderReference { Type = type, Id = _destinationMain!.GetIdOfPart(header) };
                    OpenXmlElement? anchor = firstSourceSection.ChildElements.FirstOrDefault(x => x is not HeaderReference);
                    if (anchor == null) firstSourceSection.Append(reference); else firstSourceSection.InsertBefore(reference, anchor);
                }
                if (destinationBody.Descendants<FooterReference>().Any(x => x.Type?.Value == type)
                    && !firstSourceSection.Elements<FooterReference>().Any(x => x.Type?.Value == type)) {
                    FooterPart footer = _destinationMain!.AddNewPart<FooterPart>();
                    footer.Footer = new Footer(new Paragraph());
                    var reference = new FooterReference { Type = type, Id = _destinationMain!.GetIdOfPart(footer) };
                    OpenXmlElement? anchor = firstSourceSection.ChildElements.FirstOrDefault(x => x is not HeaderReference && x is not FooterReference);
                    if (anchor == null) firstSourceSection.Append(reference); else firstSourceSection.InsertBefore(reference, anchor);
                }
            }
        }

        private static void AttachSectionBreak(OfficeXmlNode body, OfficeXmlNode section) {
            OfficeXmlNode paragraph = body.LastChild;
            if (!paragraph.Is(W, "p") || paragraph.WChild("pPr").WChild("sectPr").Exists)
                paragraph = body.Append(body.CreateElement(W, "p"));
            paragraph.GetOrPrependChild(W, "pPr").InsertOrdered(section, WPPrView.Order);
        }

        private List<OpenXmlElement> GetImportedHeaderFooterRoots() {
            var roots = new List<OpenXmlElement>();
            foreach (OpenXmlPart part in _partMap.Values) {
                OpenXmlElement? root = part switch {
                    HeaderPart header => header.Header,
                    FooterPart footer => footer.Footer,
                    _ => null
                };
                if (root != null) {
                    roots.Add(root);
                }
            }

            return roots;
        }
    }
}
