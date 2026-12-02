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
        return SdkParagraphNode;
    }

    internal void RememberAuthoredField(WordField field) {
        _authoredField = field;
        if (_ownedTree == null) UpdateAuthoredSdkField(field);
    }

    internal void UpdateAuthoredSdkField(WordField field) {
        if (!ReferenceEquals(_authoredField, field) || _ownedTree != null) return;
        (OfficeXmlNode simple, List<OfficeXmlNode> runs) = field.CurrentNodes();
        SdkBindField(simple.SdkElement, runs);
    }

    internal static WordParagraph WrapSdkField(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode simple,
        List<OfficeXmlNode> runs) => SdkWrapField(document, paragraph.SdkElement!, simple.SdkElement, runs);

    internal static WordParagraph WrapField(WordDocument document, OfficeXmlNode paragraph, OfficeXmlNode simple,
        List<OfficeXmlNode>? runs) => paragraph.Tree != null
        ? CreateOwnedField(document, paragraph, simple, runs)
        : WrapSdkField(document, paragraph, simple, runs ?? new List<OfficeXmlNode>());
}
