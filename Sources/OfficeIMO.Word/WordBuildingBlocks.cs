using System.Collections;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>The gallery a building block appears in.</summary>
    public enum WordBuildingBlockGallery {
        /// <summary>AutoText entries.</summary>
        AutoText,
        /// <summary>Quick Parts (document parts).</summary>
        QuickParts,
        /// <summary>Cover pages.</summary>
        CoverPages,
        /// <summary>Headers.</summary>
        Headers,
        /// <summary>Footers.</summary>
        Footers,
        /// <summary>Page numbers.</summary>
        PageNumbers,
        /// <summary>Tables.</summary>
        Tables,
        /// <summary>Text boxes.</summary>
        TextBoxes,
        /// <summary>Watermarks.</summary>
        Watermarks,
        /// <summary>Equations.</summary>
        Equations,
        /// <summary>Tables of contents.</summary>
        TablesOfContents,
        /// <summary>Bibliographies.</summary>
        Bibliographies,
        /// <summary>Placeholder text of content controls.</summary>
        Placeholder,
        /// <summary>Any other gallery, such as a custom one.</summary>
        Other
    }

    /// <summary>
    /// The building blocks of a document: AutoText entries, Quick Parts and the other galleries kept in its glossary
    /// document. Get them from <see cref="WordDocument.BuildingBlocks"/>.
    /// </summary>
    public sealed class WordBuildingBlocks : IReadOnlyList<WordBuildingBlock> {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordDocument _document;

        internal WordBuildingBlocks(WordDocument document) => _document = document;

        internal WordDocument Document => _document;

        internal WordPackageModel Model => _document._ownedModel ?? throw new ObjectDisposedException(nameof(WordDocument));

        private List<OfficeXmlNode> Parts() {
            OfficeXmlNode root = WordDocument.GetGlossaryRoot(Model, create: false);
            return root.Child(W, "docParts").Children(W, "docPart").ToList();
        }

        /// <summary>The number of building blocks.</summary>
        public int Count => Parts().Count;

        /// <summary>The building block at <paramref name="index"/>, in the order the glossary document lists them.</summary>
        public WordBuildingBlock this[int index] => new(this, Parts()[index]);

        /// <summary>The first building block named <paramref name="name"/>, ignoring case, or null.</summary>
        public WordBuildingBlock? Find(string name, WordBuildingBlockGallery? gallery = null) {
            if (name == null) throw new ArgumentNullException(nameof(name));
            foreach (WordBuildingBlock block in this) {
                if (string.Equals(block.Name, name, StringComparison.OrdinalIgnoreCase) && (gallery == null || block.Gallery == gallery)) return block;
            }
            return null;
        }

        /// <summary>
        /// Adds a building block holding copies of <paramref name="content"/>: paragraphs and tables of this document,
        /// with their formatting, pictures and other related parts.
        /// </summary>
        /// <param name="name">The building block's name.</param>
        /// <param name="gallery">The gallery it appears in.</param>
        /// <param name="content">The paragraphs and tables to copy into it.</param>
        /// <param name="category">The category it is listed under in its gallery.</param>
        /// <param name="description">An optional description.</param>
        public WordBuildingBlock Add(string name, WordBuildingBlockGallery gallery, IEnumerable<WordElement> content,
            string category = "General", string? description = null) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("A building block needs a name.", nameof(name));
            if (gallery == WordBuildingBlockGallery.Other) throw new ArgumentException("Choose a named gallery for a new building block.", nameof(gallery));
            if (content == null) throw new ArgumentNullException(nameof(content));
            if (category == null) throw new ArgumentNullException(nameof(category));
            WordPackageModel model = Model;
            if (_document.IsOwnedReadOnly) throw new InvalidOperationException("The document was opened read-only.");
            string galleryToken = GalleryToken(gallery);
            List<OfficeXmlNode> blocks = content.Select(ContentNode).ToList();
            if (blocks.Count == 0) throw new ArgumentException("A building block needs at least one paragraph or table.", nameof(content));
            // Everything is checked before the glossary changes, so a rejected call leaves no partial building block.
            foreach (OfficeXmlNode block in blocks) {
                if (block.Tree == null || model.Package.FindPartName(block.Tree) == null) {
                    throw new ArgumentException("A building block holds paragraphs and tables of this document only.", nameof(content));
                }
            }

            OfficeXmlNode root = WordDocument.GetGlossaryRoot(model, create: true);
            OfficeXmlNode parts = root.Child(W, "docParts");
            if (parts.IsNone) parts = root.Append(root.CreateElement(W, "docParts"));
            OfficeXmlNode part = parts.Append(parts.CreateElement(W, "docPart"));
            OfficeXmlNode properties = part.Append(part.CreateElement(W, "docPartPr"));
            Value(properties, "name", name);
            OfficeXmlNode categoryNode = properties.Append(properties.CreateElement(W, "category"));
            Value(categoryNode, "name", category);
            Value(categoryNode, "gallery", galleryToken);
            Value(properties.Append(properties.CreateElement(W, "behaviors")), "behavior", "content");
            if (!string.IsNullOrEmpty(description)) Value(properties, "description", description!);
            Value(properties, "guid", "{" + Guid.NewGuid().ToString().ToUpperInvariant() + "}");
            OfficeXmlNode body = part.Append(part.CreateElement(W, "docPartBody"));
            string glossaryPart = model.Package.FindPartName(root.Tree!)!;
            try {
                foreach (OfficeXmlNode block in blocks) {
                    CopyBlock(model, block, body, default, glossaryPart);
                }
            } catch {
                part.Remove();
                throw;
            }
            // A part body ends with a paragraph, as Word writes it.
            if (!body.LastChild.Is(W, "p")) body.Append(body.CreateElement(W, "p"));
            model.MarkChanged();
            return new WordBuildingBlock(this, part);
        }

        /// <inheritdoc />
        public IEnumerator<WordBuildingBlock> GetEnumerator() {
            foreach (OfficeXmlNode part in Parts()) yield return new WordBuildingBlock(this, part);
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        private static OfficeXmlNode ContentNode(WordElement element) => element switch {
            WordParagraph paragraph => paragraph.ParagraphNode,
            WordTable table => table.TableNode,
            null => throw new ArgumentNullException(nameof(element)),
            _ => throw new ArgumentException("Building blocks hold paragraphs and tables; got " + element.GetType().Name + ".", nameof(element))
        };

        private static void Value(OfficeXmlNode parent, string name, string value) =>
            parent.Append(parent.CreateElement(W, name)).SetAttribute(W, "val", value);

        /// <summary>
        /// Copies a block element into <paramref name="parent"/> before <paramref name="before"/>, giving the copy its own
        /// relationships in <paramref name="destinationPart"/> to the parts and targets the original refers to. A chart gets
        /// its own copy of its part and embedded workbook, so changing one copy's data leaves the others as they were.
        /// </summary>
        internal static OfficeXmlNode CopyBlock(WordPackageModel model, OfficeXmlNode block, OfficeXmlNode parent, OfficeXmlNode before, string destinationPart) {
            if (block.Tree == null || parent.Tree == null) throw new InvalidOperationException("The content isn't part of the document.");
            string sourcePart = model.Package.FindPartName(block.Tree) ?? throw new InvalidOperationException("The content isn't part of the document.");
            OfficeXmlNode copy = new(parent.Tree, parent.Tree.ImportElement(block.Tree, block.Node));
            bool samePart = string.Equals(sourcePart, destinationPart, StringComparison.OrdinalIgnoreCase);
            string relationshipNamespace = OfficeXmlNamespaces.KnownUri(WordXml.R)!;
            List<OfficeOpcRelationship> relationships = model.Package.ReadRelationships(sourcePart);
            var mapped = new Dictionary<string, string>(StringComparer.Ordinal);
            WordPackagePartCopier? copier = null;
            foreach (OfficeXmlNode element in new[] { copy }.Concat(copy.DescendantElements())) {
                foreach (OfficeXmlAttribute attribute in element.Attributes().ToList()) {
                    if (attribute.NamespaceUri != relationshipNamespace) continue;
                    if (!mapped.TryGetValue(attribute.Value, out string? id)) {
                        OfficeOpcRelationship? relationship = relationships.FirstOrDefault(candidate => candidate.Id == attribute.Value);
                        if (relationship == null) continue;
                        string? target = relationship.IsExternal || relationship.TargetPartName == null ? null
                            : model.Package.GetPartName(relationship.TargetPartName);
                        if (target != null && WordPackagePartCopier.IsCopiedWithContent(relationship.Type)) {
                            copier ??= new WordPackagePartCopier(model.Package, model.Package);
                            string copied = copier.Copy(target);
                            copier.CopyDiagramDrawing(relationship.Type, copied, sourcePart, destinationPart);
                            id = model.Package.AddRelationship(destinationPart, relationship.Type,
                                OfficeOpcPartNames.GetRelativeTarget(destinationPart, copied));
                        } else if (samePart) {
                            id = relationship.Id;
                        } else {
                            id = relationship.IsExternal || relationship.TargetPartName == null
                                ? model.Package.AddRelationship(destinationPart, relationship.Type, relationship.Target, relationship.IsExternal)
                                : model.Package.AddRelationship(destinationPart, relationship.Type,
                                    OfficeOpcPartNames.GetRelativeTarget(destinationPart, relationship.TargetPartName));
                        }
                        mapped.Add(attribute.Value, id);
                    }
                    if (id != attribute.Value) element.SetAttribute(WordXml.R, attribute.LocalName, id);
                }
            }
            return parent.InsertBefore(copy, before);
        }

        internal static string GalleryToken(WordBuildingBlockGallery gallery) => gallery switch {
            WordBuildingBlockGallery.AutoText => "autoTxt",
            WordBuildingBlockGallery.QuickParts => "docParts",
            WordBuildingBlockGallery.CoverPages => "coverPg",
            WordBuildingBlockGallery.Headers => "hdrs",
            WordBuildingBlockGallery.Footers => "ftrs",
            WordBuildingBlockGallery.PageNumbers => "pgNum",
            WordBuildingBlockGallery.Tables => "tbls",
            WordBuildingBlockGallery.TextBoxes => "txtBox",
            WordBuildingBlockGallery.Watermarks => "watermarks",
            WordBuildingBlockGallery.Equations => "eq",
            WordBuildingBlockGallery.TablesOfContents => "tblOfContents",
            WordBuildingBlockGallery.Bibliographies => "bib",
            WordBuildingBlockGallery.Placeholder => "placeholder",
            _ => throw new ArgumentOutOfRangeException(nameof(gallery), gallery, null)
        };

        internal static WordBuildingBlockGallery ParseGallery(string? token) => token switch {
            "autoTxt" => WordBuildingBlockGallery.AutoText,
            "docParts" => WordBuildingBlockGallery.QuickParts,
            "coverPg" => WordBuildingBlockGallery.CoverPages,
            "hdrs" => WordBuildingBlockGallery.Headers,
            "ftrs" => WordBuildingBlockGallery.Footers,
            "pgNum" or "pgNumT" or "pgNumB" or "pgNumMargins" => WordBuildingBlockGallery.PageNumbers,
            "tbls" => WordBuildingBlockGallery.Tables,
            "txtBox" => WordBuildingBlockGallery.TextBoxes,
            "watermarks" => WordBuildingBlockGallery.Watermarks,
            "eq" => WordBuildingBlockGallery.Equations,
            "tblOfContents" => WordBuildingBlockGallery.TablesOfContents,
            "bib" => WordBuildingBlockGallery.Bibliographies,
            "placeholder" => WordBuildingBlockGallery.Placeholder,
            _ => WordBuildingBlockGallery.Other
        };
    }

    /// <summary>One building block of a document's glossary.</summary>
    public sealed class WordBuildingBlock {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private readonly WordBuildingBlocks _blocks;
        private readonly OfficeXmlNode _part;

        internal WordBuildingBlock(WordBuildingBlocks blocks, OfficeXmlNode part) {
            _blocks = blocks;
            _part = part;
        }

        private OfficeXmlNode Properties => _part.Child(W, "docPartPr");

        /// <summary>The building block's name.</summary>
        public string Name => Properties.Child(W, "name").Attribute(W, "val") ?? string.Empty;

        /// <summary>The gallery the building block appears in.</summary>
        public WordBuildingBlockGallery Gallery => WordBuildingBlocks.ParseGallery(Properties.Child(W, "category").Child(W, "gallery").Attribute(W, "val"));

        /// <summary>The category the building block is listed under.</summary>
        public string Category => Properties.Child(W, "category").Child(W, "name").Attribute(W, "val") ?? string.Empty;

        /// <summary>The building block's description, or null.</summary>
        public string? Description => Properties.Child(W, "description").Attribute(W, "val");

        /// <summary>The building block's identifier, or null when it has none.</summary>
        public Guid? Id => Guid.TryParse(Properties.Child(W, "guid").Attribute(W, "val"), out Guid id) ? id : null;

        /// <summary>The plain text of the building block's paragraphs, one line per paragraph.</summary>
        public string Text => string.Join(Environment.NewLine, _part.Child(W, "docPartBody").DescendantElements(W, "p")
            .Select(paragraph => string.Concat(paragraph.DescendantElements(W, "t").Select(text => text.InnerText))));

        /// <summary>
        /// Inserts a copy of the building block's content after <paramref name="paragraph"/>, as Word does when an
        /// AutoText entry or Quick Part is inserted. Returns the paragraphs inserted.
        /// </summary>
        public IReadOnlyList<WordParagraph> InsertAfter(WordParagraph paragraph) {
            if (paragraph == null) throw new ArgumentNullException(nameof(paragraph));
            WordPackageModel model = _blocks.Model;
            if (_blocks.Document.IsOwnedReadOnly) throw new InvalidOperationException("The document was opened read-only.");
            OfficeXmlNode anchor = paragraph.ParagraphNode;
            if (anchor.Parent.IsNone) throw new InvalidOperationException("The paragraph must be attached to insert after it.");
            string destination = model.Package.FindPartName(anchor.Tree!) ?? throw new InvalidOperationException("The paragraph isn't part of the document.");
            paragraph.MarkInlineEdit(anchor);
            // Identifiers in use are read before the copies join the document, so each copy gets its own.
            var identifiers = new WordDocumentMerge.DestinationIdentifiers(WordPackageView.For(_blocks.Document).Main!);
            var inserted = new List<WordParagraph>();
            var copies = new List<OfficeXmlNode>();
            OfficeXmlNode before = anchor.NextSibling;
            foreach (OfficeXmlNode block in _part.Child(W, "docPartBody").Children().ToList()) {
                if (!block.Is(W, "p") && !block.Is(W, "tbl") && !block.Is(W, "sdt")) continue;
                OfficeXmlNode copy = WordBuildingBlocks.CopyBlock(model, block, anchor.Parent, before, destination);
                copies.Add(copy);
                if (copy.Is(W, "p")) inserted.Add(WordParagraph.Wrap(_blocks.Document, copy, copy.WElements("r").LastOrDefault()));
            }
            WordDocumentMerge.RemapBookmarks(copies, identifiers);
            WordDocumentMerge.RemapParagraphIds(copies, identifiers);
            foreach (OfficeXmlNode copy in copies) {
                WordDrawingIdAllocator.Reassign(_blocks.Document, copy);
                _blocks.Document.AssignNewSdtIds(copy);
            }
            // The remapped identifiers bypass the document's counters, so the next allocation scans again.
            _blocks.Document.InvalidateIdentifierState();
            foreach (WordParagraph added in inserted) added.RefreshParent();
            model.MarkChanged();
            return inserted;
        }

        /// <summary>Removes the building block from the glossary.</summary>
        public void Remove() {
            if (_part.Parent.IsNone) return;
            _part.Remove();
            _blocks.Model.MarkChanged();
        }
    }
}
