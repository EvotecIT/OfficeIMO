using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Reads and writes the core properties of an Excel workbook. The store remains associated with its workbook across saves.
    /// </summary>
    internal sealed class ExcelCorePropertyStore : IOfficeDocumentPropertyStore {
        private readonly ExcelDocument _document;

        /// <summary>
        /// Creates a new wrapper for core document properties bound to the given document.
        /// </summary>
        internal ExcelCorePropertyStore(ExcelDocument document) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            // A workbook that has not opened its package reads the core properties when one is first asked for.
            if (!document.IsPackageDeferred) EnsureCorePropertiesPart();
        }

        private void EnsureCorePropertiesPart() {
            // Touch the package properties to ensure the backing object is initialized.
            try {
                _document.TouchMaterializedPackageProperties();
            } catch (ObjectDisposedException) {
                // Package properties are best-effort when the package is already disposed.
            } catch (InvalidOperationException) {
                // Some package states do not expose core properties yet; callers retry on set.
            }
        }

        private string? GetText(int ns, string name) =>
            _document.TryReadOwnedCoreProperty(ns, name, out string? value) ? value : _document.ReadMaterializedCoreText(name);

        private void SetText(int ns, string name, string? value) {
            if (_document.TrySetOwnedCoreProperty(ns, name, value)) return;
            EnsureCorePropertiesPart();
            _document.WriteMaterializedCoreText(name, value);
            _document.MarkPackagePropertiesDirty();
        }

        private DateTime? GetDate(int ns, string name) {
            if (!_document.TryReadOwnedCoreProperty(ns, name, out string? value)) return _document.ReadMaterializedCoreDate(name);
            return value == null ? null : XmlConvert.ToDateTime(value, XmlDateTimeSerializationMode.Utc);
        }

        private void SetDate(int ns, string name, DateTime? value) {
            if (_document.TrySetOwnedCoreProperty(ns, name, value.HasValue ? FormatPackageDate(value.Value) : null)) return;
            EnsureCorePropertiesPart();
            _document.WriteMaterializedCoreDate(name, value);
            _document.MarkPackagePropertiesDirty();
        }

        internal static string FormatPackageDate(DateTime value) {
            DateTime utc = value.Kind == DateTimeKind.Local ? value.ToUniversalTime() : value;
            return XmlConvert.ToString(utc, "yyyy-MM-dd'T'HH:mm:ss.fffffff'Z'");
        }

        /// <summary>The document creator/author.</summary>
        public string? GetText(OfficeCoreProperty property) {
            (int ns, string name) = Map(property);
            return GetText(ns, name);
        }

        public void SetText(OfficeCoreProperty property, string? value) {
            (int ns, string name) = Map(property);
            SetText(ns, name, value);
        }

        public DateTime? GetDate(OfficeCoreProperty property) {
            (int ns, string name) = Map(property);
            return GetDate(ns, name);
        }

        public void SetDate(OfficeCoreProperty property, DateTime? value) {
            (int ns, string name) = Map(property);
            SetDate(ns, name, value);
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
    }
}
