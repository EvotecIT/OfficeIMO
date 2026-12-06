using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Built-in (core) document properties for an Excel workbook, such as Title and Author.
    /// The wrapper remains associated with its workbook across saves.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class ExcelBuiltinDocumentProperties {
        private readonly ExcelDocument _document;

        /// <summary>
        /// Creates a new wrapper for core document properties bound to the given document.
        /// </summary>
        public ExcelBuiltinDocumentProperties(ExcelDocument document) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            document.Properties = this;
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
        public string? Creator {
            get => GetText(OfficeXmlNamespaces.DublinCore, "creator");
            set => SetText(OfficeXmlNamespaces.DublinCore, "creator", value);
        }

        /// <summary>Document title.</summary>
        public string? Title {
            get => GetText(OfficeXmlNamespaces.DublinCore, "title");
            set => SetText(OfficeXmlNamespaces.DublinCore, "title", value);
        }

        /// <summary>Document description/summary.</summary>
        public string? Description {
            get => GetText(OfficeXmlNamespaces.DublinCore, "description");
            set => SetText(OfficeXmlNamespaces.DublinCore, "description", value);
        }

        /// <summary>Document category.</summary>
        public string? Category {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "category");
            set => SetText(OfficeXmlNamespaces.CoreProperties, "category", value);
        }

        /// <summary>Comma- or space-separated keywords.</summary>
        public string? Keywords {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "keywords");
            set => SetText(OfficeXmlNamespaces.CoreProperties, "keywords", value);
        }

        /// <summary>Document subject.</summary>
        public string? Subject {
            get => GetText(OfficeXmlNamespaces.DublinCore, "subject");
            set => SetText(OfficeXmlNamespaces.DublinCore, "subject", value);
        }

        /// <summary>Revision number.</summary>
        public string? Revision {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "revision");
            set => SetText(OfficeXmlNamespaces.CoreProperties, "revision", value);
        }

        /// <summary>Last modified by user.</summary>
        public string? LastModifiedBy {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "lastModifiedBy");
            set => SetText(OfficeXmlNamespaces.CoreProperties, "lastModifiedBy", value);
        }

        /// <summary>Document version.</summary>
        public string? Version {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "version");
            set => SetText(OfficeXmlNamespaces.CoreProperties, "version", value);
        }

        /// <summary>Creation timestamp (UTC).</summary>
        public DateTime? Created {
            get => GetDate(OfficeXmlNamespaces.DublinCoreTerms, "created");
            set => SetDate(OfficeXmlNamespaces.DublinCoreTerms, "created", value);
        }

        /// <summary>Last modified timestamp (UTC).</summary>
        public DateTime? Modified {
            get => GetDate(OfficeXmlNamespaces.DublinCoreTerms, "modified");
            set => SetDate(OfficeXmlNamespaces.DublinCoreTerms, "modified", value);
        }

        /// <summary>Last printed timestamp (UTC).</summary>
        public DateTime? LastPrinted {
            get => GetDate(OfficeXmlNamespaces.CoreProperties, "lastPrinted");
            set => SetDate(OfficeXmlNamespaces.CoreProperties, "lastPrinted", value);
        }
    }
}
