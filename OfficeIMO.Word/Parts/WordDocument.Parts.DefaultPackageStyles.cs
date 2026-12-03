namespace OfficeIMO.Word;

public partial class WordDocument {
    internal void MarkStyleDefinitionsEdited() {
        if (_ownedModel is not { } model) return;
        model.InvalidateOwnedStyles();
        model.MarkChanged();
    }
}
