using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Extended (application) properties for an Excel workbook, e.g. Company, Manager.
    /// The wrapper remains associated with its workbook across saves.
    /// </summary>
    public sealed class ExcelApplicationProperties {
        private const int Namespace = OfficeXmlNamespaces.ExtendedProperties;
        private readonly ExcelDocument _document;

        /// <summary>
        /// Creates a new wrapper for extended (application) properties bound to the given document.
        /// </summary>
        public ExcelApplicationProperties(ExcelDocument document) {
            _document = document ?? throw new ArgumentNullException(nameof(document));
            document.ApplicationProperties = this;
        }

        private string Read(string name) => _document.TryReadOwnedApplicationProperty(name, out string? value)
            ? value ?? string.Empty
            : OfficeXmlNode.FromSdk(_document._spreadSheetDocument.ExtendedFilePropertiesPart?.Properties).Child(Namespace, name).InnerText;

        private void Set(string name, string value) {
            string text = System.Xml.XmlConvert.VerifyXmlChars(value ?? string.Empty);
            if (_document.SourceFormat == ExcelFileFormat.Xlsx && _document.TrySetOwnedApplicationProperty(name, text)) {
                _document.MarkApplicationPropertiesDirty();
                return;
            }

            SpreadsheetDocument document = _document._spreadSheetDocument;
            ExtendedFilePropertiesPart part = document.ExtendedFilePropertiesPart ?? document.AddExtendedFilePropertiesPart();
            part.Properties ??= new Properties();
            SetProperty(OfficeXmlNode.FromSdk(part.Properties), name, text);
            _document.MarkApplicationPropertiesDirty();
        }

        internal static void SetProperty(OfficeXmlNode root, string name, string value) {
            OfficeXmlNode property = root.Child(Namespace, name);
            if (property.IsNone) {
                OfficeXmlNode last = root.LastChild;
                property = root.InsertBefore(root.CreateElement(Namespace, name), last.LocalName == "extLst" ? last : default);
            }
            property.SetInnerText(value);
        }

        /// <summary>Company property stored in the Extended File Properties part.</summary>
        public string Company {
            get => Read("Company");
            set => Set("Company", value);
        }

        /// <summary>Manager property stored in the Extended File Properties part.</summary>
        public string Manager {
            get => Read("Manager");
            set => Set("Manager", value);
        }

        /// <summary>Application name (producer) stored in the Extended File Properties part.</summary>
        public string ApplicationName {
            get => Read("Application");
            set => Set("Application", value);
        }
    }
}
