using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint {
    /// <summary>
    ///     Reads and writes the core properties of a PowerPoint presentation.
    /// </summary>
    internal sealed class PowerPointCorePropertyStore : IOfficeDocumentPropertyStore {
        private readonly PowerPointDocument _document;
        private bool _hasReadOnlyLegacyDateOverrides;
        private DateTime? _readOnlyLegacyCreated;
        private DateTime? _readOnlyLegacyModified;
        private DateTime? _readOnlyLegacyLastPrinted;

        internal PowerPointCorePropertyStore(PowerPointDocument document) {
            _document = document;
        }

        public string? GetText(OfficeCoreProperty property) {
            (int ns, string name) = Map(property);
            return _document.ReadBuiltinProperty(ns, name);
        }

        public void SetText(OfficeCoreProperty property, string? value) {
            (int ns, string name) = Map(property);
            _document.WriteBuiltinProperty(ns, name, value);
        }

        public DateTime? GetDate(OfficeCoreProperty property) {
            if (_hasReadOnlyLegacyDateOverrides) {
                return property switch {
                    OfficeCoreProperty.Created => _readOnlyLegacyCreated,
                    OfficeCoreProperty.Modified => _readOnlyLegacyModified,
                    _ => _readOnlyLegacyLastPrinted
                };
            }

            (int ns, string name) = Map(property);
            return _document.ReadBuiltinDateProperty(ns, name);
        }

        public void SetDate(OfficeCoreProperty property, DateTime? value) {
            (int ns, string name) = Map(property);
            _document.WriteBuiltinDateProperty(ns, name, value);
        }

        private static (int Namespace, string Name) Map(OfficeCoreProperty property) => property switch {
            OfficeCoreProperty.Author => (OfficeXmlNamespaces.DublinCore, "creator"),
            OfficeCoreProperty.Title => (OfficeXmlNamespaces.DublinCore, "title"),
            OfficeCoreProperty.Subject => (OfficeXmlNamespaces.DublinCore, "subject"),
            OfficeCoreProperty.Description => (OfficeXmlNamespaces.DublinCore, "description"),
            OfficeCoreProperty.Keywords => (OfficeXmlNamespaces.CoreProperties, "keywords"),
            OfficeCoreProperty.Category => (OfficeXmlNamespaces.CoreProperties, "category"),
            OfficeCoreProperty.LastModifiedBy => (OfficeXmlNamespaces.CoreProperties, "lastModifiedBy"),
            OfficeCoreProperty.Revision => (OfficeXmlNamespaces.CoreProperties, "revision"),
            OfficeCoreProperty.Version => (OfficeXmlNamespaces.CoreProperties, "version"),
            OfficeCoreProperty.Created => (OfficeXmlNamespaces.DublinCoreTerms, "created"),
            OfficeCoreProperty.Modified => (OfficeXmlNamespaces.DublinCoreTerms, "modified"),
            OfficeCoreProperty.LastPrinted => (OfficeXmlNamespaces.CoreProperties, "lastPrinted"),
            _ => throw new ArgumentOutOfRangeException(nameof(property))
        };

        internal void SetReadOnlyLegacyDateOverrides(DateTime? created,
            DateTime? modified, DateTime? lastPrinted) {
            _hasReadOnlyLegacyDateOverrides = true;
            _readOnlyLegacyCreated = AsUtc(created);
            _readOnlyLegacyModified = AsUtc(modified);
            _readOnlyLegacyLastPrinted = AsUtc(lastPrinted);
        }

        private static DateTime? AsUtc(DateTime? value) => value.HasValue
            ? value.Value.ToUniversalTime()
            : null;
    }
}
