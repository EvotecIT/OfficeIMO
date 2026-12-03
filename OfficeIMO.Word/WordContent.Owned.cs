using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public sealed partial class WordRange {
        private WordBookmark CreateBookmark(OfficeXmlNode paragraph, OfficeXmlNode start) =>
            new(_document, paragraph, start);
    }

    internal static partial class WordFieldInventory {
        /// <summary>The document's fields, keyed by the nodes the converters read.</summary>
        internal static IReadOnlyList<FieldInfoCandidate> InspectWithSource(WordDocument document) =>
            InspectStories(WordPackageView.For(document).Main is { } main ? EnumerateFieldRoots(main) : Enumerable.Empty<NodeFieldRoot>());

        /// <summary>The document body, or none once the document is disposed and kept no copy.</summary>
        internal static OfficeXmlNode BodyNode(WordDocument document) =>
            (document._ownedModel ?? document.DisposedReadModel) is { } model
                ? new OfficeXmlNode(model.Document, model.Body)
                : default;
    }
}
