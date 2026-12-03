using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        // Where detached content of this document went when it was attached in another tree, and where content attached
        // here came from; null until that happens.
        internal WordMovedNodes? _movedNodes;

        /// <summary>
        /// Whether this document only holds a paragraph created without a document, until it is added to one. Its elements
        /// are copied into the document the paragraph joins.
        /// </summary>
        internal bool IsDetachedParagraphHost { get; private set; }

        /// <summary>
        /// A document on OfficeIMO's own package to hold a paragraph created without a document, or null when documents
        /// can't be created without the SDK.
        /// </summary>
        internal static WordDocument? CreateDetachedParagraphHost() {
            WordDocument? host = TryCreateWithoutSdk(filePath: null, stream: null, DocumentPersistenceMode.Explicit,
                DefaultThemedDocumentPackage.Value);
            if (host != null) host.IsDetachedParagraphHost = true;
            return host;
        }
    }
}
