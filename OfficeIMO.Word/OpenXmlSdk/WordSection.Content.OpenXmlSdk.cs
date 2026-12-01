using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    // The SDK side of the section content in WordSection.*.cs: the section properties of an SDK-backed document, the
    // SDK body the section walks read, and the SDK-typed entry points other code still calls, forwarding to the node code.
    public partial class WordSection {
        private SectionProperties? _sdkSectionProperties;

        internal SectionProperties _sectionProperties {
            get {
                EnsureSdkSection();
                return _sdkSectionProperties ?? throw new InvalidOperationException("The section is no longer part of the document.");
            }
            set => _sdkSectionProperties = value;
        }

        private OfficeXmlNode SdkSectionNode => OfficeXmlNode.FromSdk(_sectionProperties);

        /// <summary>The body of the section's SDK package.</summary>
        private OfficeXmlNode SdkSectionBody => OfficeXmlNode.FromSdk(_wordprocessingDocument?.MainDocumentPart?.Document?.Body);

        /// <summary>The body of the document's SDK package, opening it for an owned document.</summary>
        private static OfficeXmlNode SdkDocumentBody(WordDocument document) => OfficeXmlNode.FromSdk(document._document?.Body);

        /// <summary>The body of the document's SDK package, read through the package.</summary>
        private static OfficeXmlNode SdkPackageBody(WordDocument document) =>
            OfficeXmlNode.FromSdk(document._wordprocessingDocument?.MainDocumentPart?.Document?.Body);

        /// <summary>The body children of one section while a document-wide snapshot scope is open, otherwise null.</summary>
        private List<OfficeXmlNode>? SdkBodySectionSnapshot(OfficeXmlNode body, int section) =>
            body.SdkElement is Body sdkBody && _document.GetBodySectionSnapshot(sdkBody) is { } snapshot
                ? snapshot[section].Select(OfficeXmlNode.FromSdk).ToList()
                : null;

        /// <summary>
        /// Gets or sets the footnote properties for the section.
        /// </summary>
        internal FootnoteProperties FootnoteProperties {
            get {
                var fp = _sectionProperties.GetFirstChild<FootnoteProperties>();
                if (fp == null) {
                    fp = new FootnoteProperties();
                    _sectionProperties.InsertAt(fp, 0);
                }
                return fp;
            }
            set {
                var existing = _sectionProperties.GetFirstChild<FootnoteProperties>();
                existing?.Remove();
                if (value != null) {
                    _sectionProperties.InsertAt(value, 0);
                }
            }
        }

        /// <summary>
        /// Gets or sets the endnote properties for the section.
        /// </summary>
        internal EndnoteProperties EndnoteProperties {
            get {
                var ep = _sectionProperties.GetFirstChild<EndnoteProperties>();
                if (ep == null) {
                    ep = new EndnoteProperties();
                    _sectionProperties.InsertAt(ep, 0);
                }
                return ep;
            }
            set {
                var existing = _sectionProperties.GetFirstChild<EndnoteProperties>();
                existing?.Remove();
                if (value != null) {
                    var refNode = _sectionProperties.Elements<FooterReference>().Cast<OpenXmlElement>()
                        .Concat(_sectionProperties.Elements<HeaderReference>()).LastOrDefault();
                    if (refNode != null) {
                        _sectionProperties.InsertAfter(value, refNode);
                    } else {
                        _sectionProperties.InsertAt(value, 0);
                    }
                }
            }
        }

        /// <summary>
        /// Gets or sets the page numbering configuration for the section.
        /// </summary>
        internal PageNumberType PageNumberType {
            get {
                var pn = _sectionProperties.GetFirstChild<PageNumberType>();
                if (pn == null) {
                    pn = new PageNumberType();
                    _sectionProperties.AddChild(pn, true);
                }
                return pn;
            }
            set {
                var existing = _sectionProperties.GetFirstChild<PageNumberType>();
                existing?.Remove();
                if (value != null) {
                    _sectionProperties.AddChild(value, true);
                }
            }
        }

        internal List<OpenXmlElement> GetSectionBodyChildren() =>
            GetSectionBodyChildNodes().Select(node => (OpenXmlElement)node.SdkElement!).ToList();

        internal static List<List<OpenXmlElement>> SplitBodyBySection(Body body, int sectionCount) =>
            SplitBodyBySection(OfficeXmlNode.FromSdk(body), sectionCount)
                .Select(section => section.Select(node => (OpenXmlElement)node.SdkElement!).ToList()).ToList();

        private IEnumerable<(Paragraph Paragraph, Run Run, TReference Reference)> EnumerateNoteReferences<TReference>()
            where TReference : OpenXmlElement {
            string name = typeof(TReference) == typeof(FootnoteReference) ? "footnoteReference"
                : typeof(TReference) == typeof(EndnoteReference) ? "endnoteReference"
                : throw new NotSupportedException(typeof(TReference).Name);
            foreach (var (paragraph, run, reference) in EnumerateNoteReferenceNodes(name)) {
                if (reference.SdkElement is TReference typed) yield return ((Paragraph)paragraph.SdkElement!, (Run)run.SdkElement!, typed);
            }
        }

        internal bool TryGetLastBlocks(out OpenXmlElement? lastBlock, out Paragraph? lastParagraph) {
            bool found = TryGetLastBodyBlocks(out OfficeXmlNode block, out OfficeXmlNode paragraph);
            lastBlock = (OpenXmlElement?)block.SdkElement;
            lastParagraph = (Paragraph?)paragraph.SdkElement;
            return found;
        }

        internal bool TryGetBlocksAfter(OpenXmlElement? lastBlock, Paragraph? lastParagraph, List<Paragraph> paragraphs, List<Table> tables) {
            var paragraphNodes = new List<OfficeXmlNode>();
            var tableNodes = new List<OfficeXmlNode>();
            bool found = TryGetBodyBlocksAfter(OfficeXmlNode.FromSdk(lastBlock), OfficeXmlNode.FromSdk(lastParagraph), paragraphNodes, tableNodes);
            paragraphs.Clear();
            tables.Clear();
            foreach (OfficeXmlNode paragraph in paragraphNodes) paragraphs.Add((Paragraph)paragraph.SdkElement!);
            foreach (OfficeXmlNode table in tableNodes) tables.Add((Table)table.SdkElement!);
            return found;
        }

        internal static IReadOnlyList<WordElement> WrapBlockElements(WordDocument document, IEnumerable<OpenXmlElement> blocks,
            CancellationToken cancellationToken = default) =>
            WrapBlockElements(document, blocks.Select(OfficeXmlNode.FromSdk), cancellationToken);

        internal static List<WordParagraph> ConvertParagraphsToWordParagraphs(WordDocument document, IEnumerable<Paragraph> paragraphs) =>
            ConvertParagraphsToWordParagraphs(document, paragraphs.Select(OfficeXmlNode.FromSdk));

        internal static List<WordParagraph> ConvertParagraphToWordParagraphs(WordDocument document, Paragraph paragraph,
            bool splitPaginationMarkers = false, CancellationToken cancellationToken = default) =>
            ConvertParagraphToWordParagraphs(document, OfficeXmlNode.FromSdk(paragraph), splitPaginationMarkers, cancellationToken);

        internal static WordElement ConvertStdBlockToWordElements(WordDocument document, SdtBlock? sdtBlock) =>
            ConvertStdBlockToWordElements(document, OfficeXmlNode.FromSdk(sdtBlock));

        internal static WordCoverPage? ConvertStdBlockToCoverPage(WordDocument document, IEnumerable<SdtBlock?> sdtBlocks) =>
            ConvertStdBlockToCoverPage(document, sdtBlocks.Select(OfficeXmlNode.FromSdk));

        // The SDK constructors of the wrapped types.
        private static WordCoverPage WrapSdkCoverPage(WordDocument document, OfficeXmlNode block) =>
            new(document, (SdtBlock)block.SdkElement!);

        private static WordTableOfContent WrapSdkTableOfContent(WordDocument document, OfficeXmlNode block) =>
            new(document, (SdtBlock)block.SdkElement!, queueUpdateOnOpen: false);

        internal static WordEmbeddedDocument WrapSdkEmbeddedDocument(WordDocument document, OfficeXmlNode altChunk) =>
            new(document, (AltChunk)altChunk.SdkElement!);

        private static WordEmbeddedObject WrapSdkEmbeddedObject(WordDocument document, OfficeXmlNode run) =>
            new(document, (Run)run.SdkElement!);

        private static WordParagraph WrapSdkBookmark(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode bookmarkStart) =>
            new(document, (Paragraph)paragraph.SdkElement!, (BookmarkStart)bookmarkStart.SdkElement!);

        /// <summary>Marks a logical run that stands for a cached page break, as the paginating readers look for.</summary>
        private static void MarkCachedPageBreak(OfficeXmlNode run) =>
            ((OpenXmlElement)run.SdkElement!).AddAnnotation(new LastRenderedPageBreak());

        internal void BindSdkSection(WordSection sdk, object?[] nodes) {
            int node = _ownedSectionNode.Node;
            if (_document.IsDisposed && !ReferenceEquals(_ownedSectionNode.Tree, _document._ownedNodeTree)) {
                node = _document.DisposedCopyNode(node);
            }
            if (node < 0 || node >= nodes.Length || !ReferenceEquals(nodes[node], sdk._sdkSectionProperties)) return;
            _ownedSectionNode = default;
            _sdkSectionProperties = sdk._sdkSectionProperties;
            _sdkDocument = sdk._sdkDocument;
            _paragraph = sdk._paragraph;
            _headers.Default = RebindStory(_headers.Default, sdk._headers.Default);
            _headers.First = RebindStory(_headers.First, sdk._headers.First);
            _headers.Even = RebindStory(_headers.Even, sdk._headers.Even);
            _footers.Default = RebindStory(_footers.Default, sdk._footers.Default);
            _footers.First = RebindStory(_footers.First, sdk._footers.First);
            _footers.Even = RebindStory(_footers.Even, sdk._footers.Even);

            static T? RebindStory<T>(T? owned, T? loaded) where T : WordHeaderFooter =>
                owned != null && loaded != null && owned.BindSdkStory(loaded) ? owned : loaded;
        }

        internal bool HasSdkSection => _sdkSectionProperties != null;
    }

    // The SDK side of WordHeaderFooter: the SDK header or footer element and part of an SDK-backed story.
    public partial class WordHeaderFooter {
        private protected HeaderFooterValues _type;
        private protected HeaderPart? _headerPart;

        /// <summary>
        /// Underlying OpenXML header element associated with this header or footer.
        /// </summary>
        internal Header? _header {
            get => _headerElement ??= (ResolveSdkStory() as Header);
            set => _headerElement = value;
        }
        private Header? _headerElement;

        /// <summary>
        /// Underlying OpenXML footer element associated with this header or footer.
        /// </summary>
        internal Footer? _footer {
            get => _footerElement ??= (ResolveSdkStory() as Footer);
            set => _footerElement = value;
        }
        private Footer? _footerElement;

        protected private FooterPart? _footerPart;
        /// <summary>
        /// Gets direct native header/footer children without flattening paragraphs into run wrappers.
        /// </summary>
        internal OpenXmlElementList ChildElements {
            get {
                var container = (OpenXmlCompositeElement?)_header ?? _footer;
                return container?.ChildElements ?? default;
            }
        }

        /// <summary>The SDK header or footer element, resolving an owned story to the SDK package.</summary>
        private OfficeXmlNode SdkStoryRoot => OfficeXmlNode.FromSdk((OpenXmlCompositeElement?)_header ?? _footer);

        /// <summary>The SDK paragraph of a paragraph handle, resolving an owned paragraph to the SDK package.</summary>
        private static OfficeXmlNode SdkParagraphNode(WordParagraph paragraph) => OfficeXmlNode.FromSdk(paragraph._paragraph);

        private static WordBookmark WrapSdkBookmark(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode bookmarkStart) =>
            new(document, (Paragraph)paragraph.SdkElement!, (BookmarkStart)bookmarkStart.SdkElement!);
    }
}
