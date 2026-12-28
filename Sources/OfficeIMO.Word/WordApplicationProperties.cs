using System.Globalization;
using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word {
    /// <summary>Provides access to the extended application properties of a Word document.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordApplicationProperties {
        private const int Extended = OfficeXmlNamespaces.ExtendedProperties;
        private readonly WordDocument _document;

        /// <summary>Initializes a new instance bound to the specified document.</summary>
        /// <param name="document">Parent document.</param>
        internal WordApplicationProperties(WordDocument document) {
            _document = document;
            document.ApplicationProperties = this;
        }

        /// <summary>
        /// Gets or sets the application name that created the document.
        /// </summary>
        public string Application {
            get => ReadText("Application") ?? string.Empty;
            set => Write("Application", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets the version of the application that created the document.
        /// </summary>
        public string ApplicationVersion {
            get => ReadText("AppVersion") ?? string.Empty;
            set => Write("AppVersion", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets the total number of paragraphs in the document.
        /// </summary>
        public string Paragraphs {
            get => ReadText("Paragraphs") ?? string.Empty;
            set => Write("Paragraphs", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets the total number of pages in the document.
        /// </summary>
        public string Pages {
            get => ReadText("Pages") ?? string.Empty;
            set => Write("Pages", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets the character count of the document.
        /// </summary>
        public string Characters {
            get => ReadText("Characters") ?? string.Empty;
            set => Write("Characters", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets the character count including spaces.
        /// </summary>
        public string CharactersWithSpaces {
            get => ReadText("CharactersWithSpaces") ?? string.Empty;
            set => Write("CharactersWithSpaces", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets the company associated with the document.
        /// </summary>
        public string Company {
            get => ReadText("Company") ?? string.Empty;
            set => Write("Company", value ?? string.Empty);
        }

        /// <summary>
        /// Gets or sets whether the extended-properties part contains legacy digital-signature metadata.
        /// This flag does not indicate that the package has a valid cryptographic signature.
        /// </summary>
        public bool HasDigitalSignatureMetadata {
            get => Read("DigSig").Exists;
            set {
                Write("DigSig", value ? string.Empty : null, replace: true);
                if (_document._ownedModel is { } model) model.HasApplicationSignatureMetadata = Read("DigSig").Exists;
            }
        }

        /// <summary>
        /// Gets or sets the document security information.
        /// </summary>
        public int? DocumentSecurity {
            get => int.TryParse(ReadText("DocSecurity"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("DocSecurity", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        /// <summary>
        /// Gets or sets the hidden slides information for the document.
        /// </summary>
        public int? HiddenSlides {
            get => int.TryParse(ReadText("HiddenSlides"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("HiddenSlides", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        /// <summary>
        /// Gets or sets the base address used for resolving hyperlinks.
        /// </summary>
        public string? HyperlinkBase {
            get => ReadText("HyperlinkBase");
            set => Write("HyperlinkBase", value, replace: true);
        }

        /// <summary>
        /// Gets or sets the total number of lines in the document.
        /// </summary>
        public int? Lines {
            get => int.TryParse(ReadText("Lines"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("Lines", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        /// <summary>
        /// Gets or sets the manager associated with the document.
        /// </summary>
        public string? Manager {
            get => ReadText("Manager");
            set => Write("Manager", value, replace: true);
        }

        /// <summary>
        /// Gets or sets a value indicating whether hyperlinks have changed.
        /// </summary>
        public bool? HyperlinksChanged {
            get => ReadBoolean("HyperlinksChanged");
            set => Write("HyperlinksChanged", value.HasValue ? XmlConvert.ToString(value.Value) : null, replace: true);
        }

        /// <summary>
        /// Gets or sets the notes information for the document.
        /// </summary>
        public int? Notes {
            get => int.TryParse(ReadText("Notes"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("Notes", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        /// <summary>
        /// Gets or sets the multimedia clips associated with the document.
        /// </summary>
        public int? MultimediaClips {
            get => int.TryParse(ReadText("MMClips"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("MMClips", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        /// <summary>
        /// Gets or sets the total editing time for the document.
        /// </summary>
        public int? TotalTime {
            get => int.TryParse(ReadText("TotalTime"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("TotalTime", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        /// <summary>
        /// Gets or sets the scale crop information for the document.
        /// </summary>
        public bool? ScaleCrop {
            get => ReadBoolean("ScaleCrop");
            set => Write("ScaleCrop", value.HasValue ? XmlConvert.ToString(value.Value) : null, replace: true);
        }

        /// <summary>
        /// Gets or sets the presentation format used by the document.
        /// </summary>
        public string? PresentationFormat {
            get => ReadText("PresentationFormat");
            set => Write("PresentationFormat", value, replace: true);
        }

        /// <summary>
        /// Gets or sets the template from which the document was created.
        /// </summary>
        public string? Template {
            get => ReadText("Template");
            set => Write("Template", value, replace: true);
        }

        /// <summary>
        /// Gets or sets a value indicating whether the document is shared.
        /// </summary>
        public bool? SharedDocument {
            get => ReadBoolean("SharedDoc");
            set => Write("SharedDoc", value.HasValue ? XmlConvert.ToString(value.Value) : null, replace: true);
        }

        /// <summary>
        /// Gets or sets the total number of words in the document.
        /// </summary>
        public int? Words {
            get => int.TryParse(ReadText("Words"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) ? value : null;
            set => Write("Words", value?.ToString(CultureInfo.InvariantCulture), replace: true);
        }

        private OfficeXmlNode Read(string name) => _document.GetApplicationPropertiesRoot().Child(Extended, name);

        private string? ReadText(string name) {
            OfficeXmlNode property = Read(name);
            return property.Exists ? property.InnerText : null;
        }

        private bool? ReadBoolean(string name) {
            string? text = ReadText(name);
            if (text == "1") return true;
            if (text == "0") return false;
            return bool.TryParse(text, out bool value) ? value : null;
        }

        /// <summary>Removes an application version not written as two numbers with a period between them: Word can't open a document that has one.</summary>
        internal void RemoveUnreadableVersion() {
            if (ReadText("AppVersion") is { } version && !System.Text.RegularExpressions.Regex.IsMatch(version.Trim(), @"\A[0-9]+\.[0-9]+\z")) Write("AppVersion", null);
        }

        private void Write(string name, string? value, bool replace = false) {
            OfficeXmlNode properties = _document.GetApplicationPropertiesRoot(create: true);
            if (properties.IsNone) return;
            OfficeXmlNode property = properties.Child(Extended, name);
            if (value == null) {
                if (property.IsNone) return;
                property.Remove();
            } else if (property.IsNone || replace) {
                if (property.Exists) property.Remove();
                // The extended-properties all-group inserts after its first existing element.
                // A terminal extension list stays after the application properties.
                OfficeXmlNode first = properties.FirstChild;
                OfficeXmlNode boundary = first.IsExtensionMarkup() ? first : first.NextSibling;
                property = properties.InsertBefore(properties.CreateElement(Extended, name), boundary);
                if (name != "DigSig") property.SetInnerText(value);
            } else {
                if (property.InnerText == value) return;
                property.SetInnerText(value);
            }

            _document._ownedModel?.MarkChanged();
        }
    }
}
