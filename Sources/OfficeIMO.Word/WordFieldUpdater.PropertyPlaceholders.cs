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

    /// <summary>Whether the field shows a document property, variable or source that saving can fill in.</summary>
    internal static bool ShowsDocumentProperty(WordFieldType? type) => type is WordFieldType.Title or WordFieldType.Author or
        WordFieldType.Subject or WordFieldType.Keywords or WordFieldType.Comments or WordFieldType.CreateDate or
        WordFieldType.DocProperty or WordFieldType.DocVariable or WordFieldType.Citation or WordFieldType.Bibliography;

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
            if (!TryGetPropertyFieldText(document, candidate, fields, ref state, out string? value, out string? placeholder)) continue;
            if (value == null) {
                SetResultText(document, candidate, placeholder!);
                candidate.MarkPlaceholder();
            } else {
                if (value != GetResultText(candidate)) SetResultText(document, candidate, value);
                candidate.ClearUpdateMark();
            }
            fields[candidate.Marker] = value;
        }
    }

    /// <summary>Whether <see cref="FillPropertyPlaceholders"/> would change the text of a field.</summary>
    internal static bool HasOutdatedPropertyPlaceholders(WordDocument document, Dictionary<OfficeXmlNode, string?> fields) {
        if (fields.Count == 0) return false;
        FieldEvaluationState? state = null;
        foreach (MutableFieldCandidate candidate in EnumerateFields(document)) {
            if (TryGetPropertyFieldText(document, candidate, fields, ref state, out string? value, out string? placeholder) &&
                (value ?? placeholder) != GetResultText(candidate)) return true;
        }
        return false;
    }

    /// <summary>
    /// The same fields in a copy of the document, which lists its fields in the same order. A field without a counterpart
    /// there is skipped, so it keeps the text it shows.
    /// </summary>
    internal static Dictionary<OfficeXmlNode, string?> MapFieldMarkers(WordDocument document, WordDocument copy, Dictionary<OfficeXmlNode, string?> fields) {
        var mapped = new Dictionary<OfficeXmlNode, string?>();
        if (fields.Count == 0) return mapped;
        List<MutableFieldCandidate> copies = EnumerateFields(copy);
        foreach (MutableFieldCandidate candidate in EnumerateFields(document)) {
            if (!fields.TryGetValue(candidate.Marker, out string? text) || candidate.Sequence >= copies.Count) continue;
            MutableFieldCandidate match = copies[candidate.Sequence];
            if (match.PartUri == candidate.PartUri && match.InstructionText == candidate.InstructionText) mapped[match.Marker] = text;
        }
        return mapped;
    }

    /// <summary>
    /// The text a tracked property field should show, or false when the field is left alone. Without a
    /// <paramref name="value"/> the field goes back to its <paramref name="placeholder"/>.
    /// </summary>
    private static bool TryGetPropertyFieldText(WordDocument document, MutableFieldCandidate candidate, Dictionary<OfficeXmlNode, string?> fields,
        ref FieldEvaluationState? state, out string? value, out string? placeholder) {
        value = placeholder = null;
        if (candidate.IsLocked || !fields.TryGetValue(candidate.Marker, out string? last)) return false;
        WordFieldInventory.ParsedFieldInstruction parsed = WordFieldInventory.ParseInstruction(candidate.InstructionText);
        if (!ShowsDocumentProperty(parsed.FieldType) || parsed.Diagnostics.Count > 0) return false;

        placeholder = PlaceholderText(parsed.FieldType!.Value);
        string text = GetResultText(candidate);
        string? mark = candidate.UpdateMark;
        bool filled = mark is null or "false" && last == text;
        if (!filled && !(mark == PlaceholderMark && text == placeholder)) return false;

        state ??= new FieldEvaluationState(document) { IncludePendingDocumentProperties = true, FillsNewFields = true };
        if (TryEvaluate(document, candidate, parsed, state, DateTime.Now, out value, out _, out _, out _)) return true;
        bool blank = IsBlankInWord(document, parsed, filled);
        value = blank ? string.Empty : null;
        return blank || filled;
    }
}
