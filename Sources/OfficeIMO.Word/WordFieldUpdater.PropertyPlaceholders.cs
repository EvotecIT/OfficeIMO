using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    /// <summary>
    /// The value of <c>w:dirty</c> on a field that is marked only because it still shows a placeholder. A mark the caller
    /// sets is written as <c>true</c>, so saving can tell them apart, also in a copy of the field.
    /// </summary>
    internal const string PlaceholderMark = "1";

    /// <summary>The text a new field shows until it is calculated.</summary>
    internal static string PlaceholderText(WordFieldType type) => "[Document " + type + "]";

    /// <summary>Whether the field shows a document property or variable that saving can fill in.</summary>
    internal static bool ShowsDocumentProperty(WordFieldType? type) => type is WordFieldType.Title or WordFieldType.Author or
        WordFieldType.Subject or WordFieldType.Keywords or WordFieldType.Comments or WordFieldType.CreateDate or
        WordFieldType.DocProperty or WordFieldType.DocVariable;

    /// <summary>
    /// Whether Word shows nothing for a cleared property. It shows an error for a missing custom property, and a value of
    /// its own for the author and the creation date.
    /// </summary>
    private static bool IsBlankWhenCleared(WordFieldType? type) => type is WordFieldType.Title or WordFieldType.Subject or
        WordFieldType.Keywords or WordFieldType.Comments or WordFieldType.DocVariable;

    /// <summary>
    /// Writes the current property values into the property fields added since the document was opened, so Word has nothing
    /// to calculate. A field whose text the caller changed, or marked for update, is left alone, and one whose property is
    /// not set keeps its mark. <paramref name="written"/> holds the text of the last save for each instruction, which lets
    /// a later save follow a changed or removed property.
    /// </summary>
    internal static void FillPropertyPlaceholders(WordDocument document, Dictionary<string, string> written) {
        FieldEvaluationState? state = null;
        // Several fields can share an instruction, so each is compared with the last save, not with this one.
        var previous = new Dictionary<string, string>(written, written.Comparer);
        foreach (MutableFieldCandidate candidate in EnumerateFields(document)) {
            if (candidate.IsLocked) continue;
            string instruction = candidate.InstructionText;
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(instruction);
            if (!ShowsDocumentProperty(parsed.FieldType) || parsed.Diagnostics.Count > 0) continue;

            string text = GetResultText(candidate);
            string? mark = candidate.UpdateMark;
            bool placeholder = mark == PlaceholderMark && text == PlaceholderText(parsed.FieldType!.Value);
            bool filled = mark is null or "false" && previous.TryGetValue(instruction, out string? last) && last == text;
            if (!placeholder && !filled) continue;

            state ??= new FieldEvaluationState(document) { IncludePendingDocumentProperties = true };
            if (!TryEvaluate(document, candidate, parsed, state, DateTime.Now, out string? value, out _, out _, out _)) {
                if (!filled) continue;
                if (!IsBlankWhenCleared(parsed.FieldType)) {
                    SetResultText(document, candidate, PlaceholderText(parsed.FieldType!.Value));
                    candidate.MarkPlaceholder();
                    written.Remove(instruction);
                    continue;
                }
                value = string.Empty;
            }
            if (value != text) SetResultText(document, candidate, value!);
            candidate.ClearUpdateMark();
            written[instruction] = value!;
        }
    }
}
