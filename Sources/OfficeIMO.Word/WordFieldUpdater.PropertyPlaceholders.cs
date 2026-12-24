using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    /// <summary>
    /// The value of <c>w:dirty</c> on a field that is marked only because it still shows a placeholder. A mark the caller
    /// sets is written as <c>true</c>, so saving can tell them apart.
    /// </summary>
    internal const string PlaceholderMark = "1";

    /// <summary>The text a new field shows until it is calculated.</summary>
    internal static string PlaceholderText(WordFieldType type) => "[Document " + type + "]";

    /// <summary>Whether the field shows a document property or variable that saving can fill in.</summary>
    internal static bool ShowsDocumentProperty(WordFieldType? type) => type is WordFieldType.Title or WordFieldType.Author or
        WordFieldType.Subject or WordFieldType.Keywords or WordFieldType.Comments or WordFieldType.CreateDate or
        WordFieldType.DocProperty or WordFieldType.DocVariable;

    /// <summary>
    /// Whether Word shows nothing for the property or variable of the field, which has no value. A DOCPROPERTY field is blank
    /// only for a property that is there and empty: Word shows an error for one that is missing. It shows a value of its own
    /// for the author and the creation date.
    /// </summary>
    private static bool IsBlankInWord(WordDocument document, WordFieldInventory.ParsedFieldInstruction parsed) {
        if (parsed.FieldType != WordFieldType.DocProperty) {
            return parsed.FieldType is WordFieldType.Title or WordFieldType.Subject or WordFieldType.Keywords or
                WordFieldType.Comments or WordFieldType.DocVariable;
        }
        if (parsed.Instructions.FirstOrDefault() is not { } quoted) return false;
        string name = TrimQuotes(quoted);
        object? stored = (FindBuiltInProperty(name) is { } property ? ReadCoreProperty(document, property) : null)
            ?? ReadFieldCustomProperty(document, name, includePendingProperties: true).Value;
        return stored is string { Length: 0 };
    }

    /// <summary>
    /// Writes the current property values into the property fields added since the document was opened, so Word has nothing
    /// to calculate. A field whose text the caller changed, or marked for update, is left alone, and one whose property is
    /// not set keeps its mark. <paramref name="fields"/> holds the text calculated for each field by its
    /// <see cref="MutableFieldCandidate.Marker"/>, so a later save follows a changed or removed property in those fields only.
    /// </summary>
    internal static void FillPropertyPlaceholders(WordDocument document, Dictionary<OfficeXmlNode, string?> fields) {
        FieldEvaluationState? state = null;
        foreach (MutableFieldCandidate candidate in EnumerateFields(document)) {
            if (candidate.IsLocked || !fields.TryGetValue(candidate.Marker, out string? last)) continue;
            WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(candidate.InstructionText);
            if (!ShowsDocumentProperty(parsed.FieldType) || parsed.Diagnostics.Count > 0) continue;

            string text = GetResultText(candidate);
            string? mark = candidate.UpdateMark;
            bool placeholder = mark == PlaceholderMark && text == PlaceholderText(parsed.FieldType!.Value);
            bool filled = mark is null or "false" && last == text;
            if (!placeholder && !filled) continue;

            state ??= new FieldEvaluationState(document) { IncludePendingDocumentProperties = true };
            if (!TryEvaluate(document, candidate, parsed, state, DateTime.Now, out string? value, out _, out _, out _)) {
                // A TITLE field and the like can't tell a property that was never set from a cleared one, so a new one waits.
                bool blank = (filled || parsed.FieldType == WordFieldType.DocProperty) && IsBlankInWord(document, parsed);
                if (!blank) {
                    if (!filled) continue;
                    SetResultText(document, candidate, PlaceholderText(parsed.FieldType!.Value));
                    candidate.MarkPlaceholder();
                    fields[candidate.Marker] = null;
                    continue;
                }
                value = string.Empty;
            }
            if (value != text) SetResultText(document, candidate, value!);
            candidate.ClearUpdateMark();
            fields[candidate.Marker] = value!;
        }
    }
}
