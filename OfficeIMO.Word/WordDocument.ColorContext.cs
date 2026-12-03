namespace OfficeIMO.Word;

public partial class WordDocument {
    internal void MarkThemeEdited() => _ownedModel?.MarkChanged();
}
