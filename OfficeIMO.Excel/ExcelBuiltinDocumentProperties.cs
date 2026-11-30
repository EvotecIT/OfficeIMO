using DocumentFormat.OpenXml.Packaging;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Built-in (core) document properties for an Excel workbook, such as Title and Author.
    /// The wrapper remains associated with its workbook across saves.
    /// </summary>
    public sealed class ExcelBuiltinDocumentProperties {
        private SpreadsheetDocument Document => _document._spreadSheetDocument
            ?? throw new ObjectDisposedException(nameof(ExcelDocument));
        private readonly ExcelDocument _document;

        /// <summary>
        /// Creates a new wrapper for core document properties bound to the given document.
        /// </summary>
        public ExcelBuiltinDocumentProperties(ExcelDocument document) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            document.Properties = this;
            // A workbook that has not opened its SDK package reads the core properties when one is first asked for.
            if (!document.IsSdkDeferred) EnsureCorePropertiesPart();
        }

        private void EnsureCorePropertiesPart() {
            // Touch the package properties to ensure the backing object is initialized.
            try {
                GC.KeepAlive(Document.PackageProperties);
            } catch (ObjectDisposedException) {
                // Package properties are best-effort when the package is already disposed.
            } catch (InvalidOperationException) {
                // Some package states do not expose core properties yet; callers retry on set.
            }
        }

        private string? GetText(int ns, string name, Func<SpreadsheetDocument, string?> get) =>
            _document.TryReadOwnedCoreProperty(ns, name, out string? value) ? value : get(Document);

        private void SetText(int ns, string name, string? value, Action<SpreadsheetDocument, string?> set) {
            if (_document.TrySetOwnedCoreProperty(ns, name, value)) return;
            EnsureCorePropertiesPart();
            set(Document, value);
            _document.MarkPackagePropertiesDirty();
        }

        private DateTime? GetDate(int ns, string name, Func<SpreadsheetDocument, DateTime?> get) {
            if (!_document.TryReadOwnedCoreProperty(ns, name, out string? value)) return get(Document);
            return value == null ? null : XmlConvert.ToDateTime(value, XmlDateTimeSerializationMode.Utc);
        }

        private void SetDate(int ns, string name, DateTime? value, Action<SpreadsheetDocument, DateTime?> set) {
            if (_document.TrySetOwnedCoreProperty(ns, name, value.HasValue ? FormatPackageDate(value.Value) : null)) return;
            EnsureCorePropertiesPart();
            set(Document, value);
            _document.MarkPackagePropertiesDirty();
        }

        internal static string FormatPackageDate(DateTime value) {
            DateTime utc = value.Kind == DateTimeKind.Local ? value.ToUniversalTime() : value;
            return XmlConvert.ToString(utc, "yyyy-MM-dd'T'HH:mm:ss.fffffff'Z'");
        }

        /// <summary>The document creator/author.</summary>
        public string? Creator {
            get => GetText(OfficeXmlNamespaces.DublinCore, "creator", static package => package.PackageProperties.Creator);
            set => SetText(OfficeXmlNamespaces.DublinCore, "creator", value, static (package, current) => package.PackageProperties.Creator = current);
        }

        /// <summary>Document title.</summary>
        public string? Title {
            get => GetText(OfficeXmlNamespaces.DublinCore, "title", static package => package.PackageProperties.Title);
            set => SetText(OfficeXmlNamespaces.DublinCore, "title", value, static (package, current) => package.PackageProperties.Title = current);
        }

        /// <summary>Document description/summary.</summary>
        public string? Description {
            get => GetText(OfficeXmlNamespaces.DublinCore, "description", static package => package.PackageProperties.Description);
            set => SetText(OfficeXmlNamespaces.DublinCore, "description", value, static (package, current) => package.PackageProperties.Description = current);
        }

        /// <summary>Document category.</summary>
        public string? Category {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "category", static package => package.PackageProperties.Category);
            set => SetText(OfficeXmlNamespaces.CoreProperties, "category", value, static (package, current) => package.PackageProperties.Category = current);
        }

        /// <summary>Comma- or space-separated keywords.</summary>
        public string? Keywords {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "keywords", static package => package.PackageProperties.Keywords);
            set => SetText(OfficeXmlNamespaces.CoreProperties, "keywords", value, static (package, current) => package.PackageProperties.Keywords = current);
        }

        /// <summary>Document subject.</summary>
        public string? Subject {
            get => GetText(OfficeXmlNamespaces.DublinCore, "subject", static package => package.PackageProperties.Subject);
            set => SetText(OfficeXmlNamespaces.DublinCore, "subject", value, static (package, current) => package.PackageProperties.Subject = current);
        }

        /// <summary>Revision number.</summary>
        public string? Revision {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "revision", static package => package.PackageProperties.Revision);
            set => SetText(OfficeXmlNamespaces.CoreProperties, "revision", value, static (package, current) => package.PackageProperties.Revision = current);
        }

        /// <summary>Last modified by user.</summary>
        public string? LastModifiedBy {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "lastModifiedBy", static package => package.PackageProperties.LastModifiedBy);
            set => SetText(OfficeXmlNamespaces.CoreProperties, "lastModifiedBy", value, static (package, current) => package.PackageProperties.LastModifiedBy = current);
        }

        /// <summary>Document version.</summary>
        public string? Version {
            get => GetText(OfficeXmlNamespaces.CoreProperties, "version", static package => package.PackageProperties.Version);
            set => SetText(OfficeXmlNamespaces.CoreProperties, "version", value, static (package, current) => package.PackageProperties.Version = current);
        }

        /// <summary>Creation timestamp (UTC).</summary>
        public DateTime? Created {
            get => GetDate(OfficeXmlNamespaces.DublinCoreTerms, "created", static package => package.PackageProperties.Created);
            set => SetDate(OfficeXmlNamespaces.DublinCoreTerms, "created", value, static (package, current) => package.PackageProperties.Created = current);
        }

        /// <summary>Last modified timestamp (UTC).</summary>
        public DateTime? Modified {
            get => GetDate(OfficeXmlNamespaces.DublinCoreTerms, "modified", static package => package.PackageProperties.Modified);
            set => SetDate(OfficeXmlNamespaces.DublinCoreTerms, "modified", value, static (package, current) => package.PackageProperties.Modified = current);
        }

        /// <summary>Last printed timestamp (UTC).</summary>
        public DateTime? LastPrinted {
            get => GetDate(OfficeXmlNamespaces.CoreProperties, "lastPrinted", static package => package.PackageProperties.LastPrinted);
            set => SetDate(OfficeXmlNamespaces.CoreProperties, "lastPrinted", value, static (package, current) => package.PackageProperties.LastPrinted = current);
        }
    }
}
