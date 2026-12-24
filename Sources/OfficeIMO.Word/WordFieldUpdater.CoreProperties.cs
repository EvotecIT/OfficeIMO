using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    private static object? ReadCoreProperty(WordDocument document, WordCoreProperty property) =>
        document._ownedModel is { } model
            ? WordOwnedCoreProperties.Read(model, property)
            : WordCorePropertyStore.Read(document, property);

    private static bool TryEvaluateCoreProperty(WordDocument document, WordCoreProperty property,
        WordFieldInventory.ParsedFieldInstruction parsed, out string? value, out WordFieldUpdateStatus status,
        out string message) {
        object? propertyValue = ReadCoreProperty(document, property);
        string success = $"Updated from built-in document property {property}.";
        return WordOwnedCoreProperties.IsCoreDate(property)
            ? TrySetDate((DateTime?)propertyValue, parsed, success, out value, out status, out message)
            : TrySetTextValue((string?)propertyValue, parsed, success, out value, out status, out message);
    }


}
