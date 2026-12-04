using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

public partial class WordParagraph {
    private WordField? _authoredField;

    internal static WordParagraph CreateOwnedField(WordDocument document, OfficeXmlNode paragraph,
        OfficeXmlNode simple, List<OfficeXmlNode>? runs) {
        WordParagraph wrapper = CreateOwned(document, paragraph.Tree!, paragraph.Node);
        var field = new WordField(document, paragraph, simple, runs);
        field.SetAuthoringParagraph(wrapper);
        wrapper._authoredField = field;
        wrapper._ownedFieldProjection = true;
        return wrapper;
    }

    private bool _ownedFieldProjection;

    internal OfficeXmlNode EditParagraphForField() {
        if (OwnedModel is { } model) {
            WordOwnedEdits.PrepareBodyEdit(model);
            return new OfficeXmlNode(_ownedTree!, _ownedParagraphNode);
        }
        throw new ObjectDisposedException(nameof(WordDocument));
    }

    internal void RememberAuthoredField(WordField field) => _authoredField = field;

    internal static WordParagraph WrapField(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode simple,
        List<OfficeXmlNode>? runs) => paragraph.Tree != null
        ? CreateOwnedField(document, paragraph, simple, runs)
        : throw new ArgumentException("The paragraph has no element.", nameof(paragraph));
}
