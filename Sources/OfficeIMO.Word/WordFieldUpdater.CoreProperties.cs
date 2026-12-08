using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordFieldUpdater {
    private static bool TryEvaluateCoreProperty(WordDocument document, WordCoreProperty property,
        WordFieldInventory.ParsedFieldInstruction parsed, out string? value, out WordFieldUpdateStatus status,
        out string message) {
        object? propertyValue = document._ownedModel is { } model
            ? WordOwnedCoreProperties.Read(model, property)
            : ReadBuiltinCoreProperty(document.Properties, property);
        string success = $"Updated from built-in document property {property}.";
        return WordOwnedCoreProperties.IsCoreDate(property)
            ? TrySetDate((DateTime?)propertyValue, parsed, success, out value, out status, out message)
            : TrySetTextValue((string?)propertyValue, parsed, success, out value, out status, out message);
    }

    private static object? ReadBuiltinCoreProperty(WordBuiltinDocumentProperties properties, WordCoreProperty property) =>
        property switch {
            WordCoreProperty.Creator => properties.Creator,
            WordCoreProperty.Title => properties.Title,
            WordCoreProperty.Subject => properties.Subject,
            WordCoreProperty.Keywords => properties.Keywords,
            WordCoreProperty.Description => properties.Description,
            WordCoreProperty.LastModifiedBy => properties.LastModifiedBy,
            WordCoreProperty.Created => properties.Created,
            WordCoreProperty.Modified => properties.Modified,
            WordCoreProperty.LastPrinted => properties.LastPrinted,
            WordCoreProperty.Revision => properties.Revision,
            WordCoreProperty.Category => properties.Category,
            WordCoreProperty.Version => properties.Version,
            _ => throw new ArgumentOutOfRangeException(nameof(property))
        };

}
