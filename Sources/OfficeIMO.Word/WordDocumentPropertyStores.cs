using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>Whether the core properties part does not follow the format, so <see cref="Properties"/> shows only what can be read.</summary>
        internal bool HasDamagedCoreProperties => _ownedModel is { } model && WordOwnedCoreProperties.IsDamaged(model);
    }

    /// <summary>Reads and writes the core properties of a Word document.</summary>
    internal sealed class WordCorePropertyStore : IOfficeDocumentPropertyStore {
        private readonly WordDocument _document;

        internal WordCorePropertyStore(WordDocument document) => _document = document;

        public string? GetText(OfficeCoreProperty property) => (string?)ReadShown(Map(property));

        public void SetText(OfficeCoreProperty property, string? value) => Write(Map(property), value);

        public DateTime? GetDate(OfficeCoreProperty property) => (DateTime?)ReadShown(Map(property));

        // Date fields read the stored value as local time, as Word does; the saved file still holds UTC.
        public void SetDate(OfficeCoreProperty property, DateTime? value) => Write(Map(property), value?.ToLocalTime());

        private object? ReadShown(WordCoreProperty property) =>
            (_document._ownedModel ?? _document.DisposedReadModel) is { } model ? WordOwnedCoreProperties.ReadShown(model, property) : null;

        internal static object? Read(WordDocument document, WordCoreProperty property) =>
            (document._ownedModel ?? document.DisposedReadModel) is { } model
                ? WordOwnedCoreProperties.Read(model, property)
                : null;

        private void Write(WordCoreProperty property, object? value) {
            WordPackageModel model = _document.Model;
            if (_document.FileOpenAccess == FileAccess.Read) throw new IOException("Cannot modify readonly container");
            WordOwnedCoreProperties.Write(model, property, value);
        }

        private static WordCoreProperty Map(OfficeCoreProperty property) => property switch {
            OfficeCoreProperty.Author => WordCoreProperty.Creator,
            OfficeCoreProperty.Title => WordCoreProperty.Title,
            OfficeCoreProperty.Subject => WordCoreProperty.Subject,
            OfficeCoreProperty.Description => WordCoreProperty.Description,
            OfficeCoreProperty.Keywords => WordCoreProperty.Keywords,
            OfficeCoreProperty.Category => WordCoreProperty.Category,
            OfficeCoreProperty.LastModifiedBy => WordCoreProperty.LastModifiedBy,
            OfficeCoreProperty.Revision => WordCoreProperty.Revision,
            OfficeCoreProperty.Version => WordCoreProperty.Version,
            OfficeCoreProperty.Created => WordCoreProperty.Created,
            OfficeCoreProperty.Modified => WordCoreProperty.Modified,
            OfficeCoreProperty.LastPrinted => WordCoreProperty.LastPrinted,
            _ => throw new ArgumentOutOfRangeException(nameof(property))
        };
    }

    /// <summary>Keeps the custom properties of a Word document in memory; they are written when the document saves.</summary>
    internal sealed class WordCustomPropertyStore : IOfficeCustomPropertyStore {
        private readonly WordDocument _document;

        internal WordCustomPropertyStore(WordDocument document) => _document = document;

        private Dictionary<string, OfficeCustomProperty> Values => _document.CustomPropertyValues;

        public int Count => Values.Count;

        public bool TryGetValue(string name, out OfficeCustomProperty? value) => Values.TryGetValue(name, out value);

        public void Set(string name, OfficeCustomProperty value) => Values[name] = value;

        public bool Remove(string name) => Values.Remove(name);

        public IReadOnlyList<KeyValuePair<string, OfficeCustomProperty>> Snapshot() => Values.ToList();
    }
}
