using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

public partial class WordField {
    internal WordParagraph? GetSimpleFieldResultRun() {
        ResolveNodes();
        OfficeXmlNode run = _simpleField.Child(W, "r");
        if (run.IsNone) return null;
        if (run.Tree is { } tree) return WordParagraph.CreateOwned(_document, tree, _paragraph.Node, run.Node);
        return _document.RunView(_paragraph, run);
    }
}
