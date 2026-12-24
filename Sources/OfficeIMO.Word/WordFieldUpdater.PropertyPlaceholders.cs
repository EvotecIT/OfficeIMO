using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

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
    /// Whether Word shows nothing for a field that has no value to show. An empty value is always blank. Without any value,
    /// Word shows an error for a DOCPROPERTY field and a value of its own for the author and the creation date. The other
    /// fields are blank in Word, but one that was never <paramref name="filled"/> keeps its placeholder.
    /// </summary>
    private static bool IsBlankInWord(WordDocument document, WordFieldInventory.ParsedFieldInstruction parsed, bool filled) {
        string? name = parsed.Instructions.FirstOrDefault() is { } quoted ? TrimQuotes(quoted) : null;
        object? stored = parsed.FieldType switch {
            WordFieldType.Title => ReadCoreProperty(document, WordCoreProperty.Title),
            WordFieldType.Subject => ReadCoreProperty(document, WordCoreProperty.Subject),
            WordFieldType.Keywords => ReadCoreProperty(document, WordCoreProperty.Keywords),
            WordFieldType.Comments => ReadCoreProperty(document, WordCoreProperty.Description),
            WordFieldType.DocVariable when name != null => ReadFieldVariable(document, name, includePendingProperties: true).Value,
            WordFieldType.DocProperty when name != null =>
                (FindBuiltInProperty(name) is { } property ? ReadCoreProperty(document, property) : null)
                ?? ReadFieldCustomProperty(document, name, includePendingProperties: true).Value,
            _ => null
        };
        return stored is string { Length: 0 } || filled && parsed.FieldType is WordFieldType.Title or
            WordFieldType.Subject or WordFieldType.Keywords or WordFieldType.Comments or WordFieldType.DocVariable;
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
                if (!IsBlankInWord(document, parsed, filled)) {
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
