using OfficeIMO.Core.Internal.OpenXml;
using static OfficeIMO.Word.OpenXml.WordXml;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>
    /// Imports the body of one Word package into another, reconciling styles, numbering, stories and identifiers.
    /// </summary>
    internal sealed partial class WordDocumentMerge {
        private readonly WordDocument _destination;
        private readonly WordPartView _sourceView;
        private readonly WordPartView _destinationView;
        private readonly WordDocumentMergeOptions _options;
        private readonly Dictionary<string, string> _ownedPartMap = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<string> _ownedImportedStories = new();
        private readonly Dictionary<(string Source, string Destination), Dictionary<string, string>> _relationshipMaps = new();

        /// <summary>Merges the source document's package into the destination's.</summary>
        internal WordDocumentMerge(WordDocument destination, WordPartView sourceView, WordPartView destinationView, WordDocumentMergeOptions options) {
            _destination = destination;
            _sourceView = sourceView;
            _destinationView = destinationView;
            _options = options;
        }

        internal void Append(OfficeXmlNode sourceBody, OfficeXmlNode destinationBody) {
            // Identifiers already in use are captured before anything is imported.
            var identifiers = new DestinationIdentifiers(WordPackageView.For(_destination).Main!);

            OfficeXmlNode staging = StageOwnedBody(sourceBody, destinationBody, out OfficeXmlNode sourceSection);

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
            roots.AddRange(OwnedImportedHeaderFooterRoots());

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
            OwnedMergeImportedNamespaces();

            if (sourceSection.Exists && HasBodyContent(destinationBody)) {
                OfficeXmlNode first = WordFieldInventory.EnumerateFieldContent(staging).FirstOrDefault(node => node.Is(W, "sectPr"));
                if (first.IsNone) first = sourceSection;
                OwnedPreventDestinationHeaderFooterInheritance(destinationBody, first);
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

        private OfficeXmlNode EnsureDestinationStyles() => _destination.GetStyleDefinitionsRoot(create: true);

        private static void MergeNamespaceDeclarations(OfficeXmlNode source, OfficeXmlNode destination) =>
            DeclareOwnedNamespaces(source, destination);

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
                OfficeXmlTree tree = staging.Tree!;
                while (staging.FirstChild is { Exists: true } child) tree.MoveWithLeadingMarkup(child.Node, body.Node);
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

        private static void AttachSectionBreak(OfficeXmlNode body, OfficeXmlNode section) {
            OfficeXmlNode paragraph = body.LastChild;
            if (!paragraph.Is(W, "p") || paragraph.WChild("pPr").WChild("sectPr").Exists)
                paragraph = body.Append(body.CreateElement(W, "p"));
            paragraph.GetOrPrependChild(W, "pPr").InsertOrdered(section, WPPrView.Order);
        }
    }
}
