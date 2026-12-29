using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;
using System.Text.RegularExpressions;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Collection of all comments inserted into the document.
        /// </summary>
        /// <returns>List of <see cref="WordComment"/> objects for each comment.</returns>
        public IReadOnlyList<WordComment> Comments {
            get { return WordComment.GetAllComments(this); }
        }

        /// <summary>
        /// Removes comment with the specified id.
        /// </summary>
        /// <param name="commentId">Id of the comment to remove.</param>
        public void RemoveComment(string commentId) {
            var comment = this.Comments.FirstOrDefault(c => c.Id == commentId);
            comment?.Remove();
        }

        /// <summary>
        /// Removes the specified comment from the document.
        /// </summary>
        /// <param name="comment">Comment instance to remove.</param>
        public void RemoveComment(WordComment comment) {
            comment?.Remove();
        }

        /// <summary>
        /// Removes all comments from the document.
        /// </summary>
        public void RemoveAllComments() {
            foreach (var comment in this.Comments.ToList()) {
                comment.Remove();
            }
        }

        /// <summary>
        /// Sets the value of a document variable. Creates it if it does not exist.
        /// </summary>
        /// <param name="name">Variable name.</param>
        /// <param name="value">Variable value.</param>
        public void SetDocumentVariable(string name, string value) {
            ArgumentNullException.ThrowIfNull(name);
            ArgumentNullException.ThrowIfNull(value);
            DocumentVariableValues[name] = value;
        }

        /// <summary>
        /// Removes the document variable with the specified name.
        /// </summary>
        /// <param name="name">Variable name.</param>
        /// <returns><c>true</c> when the variable existed.</returns>
        public bool RemoveDocumentVariable(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return DocumentVariableValues.Remove(name);
        }

        /// <summary>
        /// Adds a bibliographic source under its <see cref="WordBibliographySource.Tag"/>.
        /// </summary>
        /// <param name="source">Source to add. Its tag must be set and must not be used by another source.</param>
        /// <returns>The added source.</returns>
        public WordBibliographySource AddBibliographySource(WordBibliographySource source) {
            ArgumentNullException.ThrowIfNull(source);
            if (string.IsNullOrEmpty(source.Tag)) throw new ArgumentException("A bibliography source needs a tag.", nameof(source));
            Dictionary<string, WordBibliographySource> sources = BibliographySourceValues;
            if (sources.ContainsKey(source.Tag!)) throw new ArgumentException("A bibliography source with tag '" + source.Tag + "' already exists.", nameof(source));
            sources.Add(source.Tag!, source);
            return source;
        }

        /// <summary>
        /// Removes the bibliographic source with the specified tag.
        /// </summary>
        /// <param name="tag">Source tag.</param>
        /// <returns><c>true</c> when the source existed.</returns>
        public bool RemoveBibliographySource(string tag) {
            ArgumentNullException.ThrowIfNull(tag);
            return BibliographySourceValues.Remove(tag);
        }

        /// <summary>
        /// Determines whether the document contains any document variables.
        /// </summary>
        public bool HasDocumentVariables => DocumentVariables.Count > 0;

        /// <summary>
        /// Enable or disable tracking of all revisions, moves and formatting changes. While it is on, edits made through
        /// this library are recorded as revisions by <see cref="RevisionAuthor"/>: added and replaced text, added and
        /// removed paragraphs and runs, and run and paragraph formatting changes.
        /// </summary>
        public bool TrackChanges {
            get => this.Settings.TrackRevisions;
            set {
                this.Settings.TrackRevisions = value;
                this.Settings.TrackFormatting = value;
                this.Settings.TrackMoves = value;
            }
        }

        /// <summary>
        /// Collection of sections contained in the document.
        /// </summary>
        public IReadOnlyList<WordSection> Sections => _disposed ? throw new ObjectDisposedException(nameof(WordDocument)) : SectionList;

        internal List<WordSection> SectionList {
            get {
                if (_ownedModel is { } model) return _ownedSections ??= WordSection.LoadOwnedSections(this, model);
                return _ownedSections ??= new List<WordSection>();
            }
        }

        /// <summary>
        /// Path to the file backing this document.
        /// </summary>
        public string? FilePath { get; internal set; }

        /// <summary>
        /// Original stream where this document was created / loaded from.
        /// </summary>
        internal Stream? OriginalStream { get; set; }

        private WordSettings? _settings;

        /// <summary>
        /// Provides access to document settings. A missing settings part is created on first use.
        /// </summary>
        public WordSettings Settings {
            get => _settings ??= new WordSettings(this);
            internal set => _settings = value;
        }

        internal OfficeXmlNode GetSettingsRoot(bool create = false) {
            if (_ownedModel is { } model) {
                OfficeXmlNode root = model.SettingsRoot(create: false);
                if (root.Exists || !create) return root;
                if (IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
                return model.SettingsRoot(create: true);
            }
            return default;
        }

        internal OfficeXmlNode GetDefaultRunProperties(bool edit) {
            OfficeXmlNode defaults;
            if (_ownedModel is { } model) {
                OfficeXmlNode styles = model.StylesRoot(create: edit && !IsOwnedReadOnly);
                defaults = edit && styles.Exists
                    ? styles.GetOrPrependChild(WordXml.W, "docDefaults")
                    : styles.WChild("docDefaults");
            } else {
                defaults = default;
            }
            if (!edit || defaults.IsNone) return defaults.WChild("rPrDefault").WChild("rPr");
            return defaults.GetOrPrependChild(WordXml.W, "rPrDefault").GetOrPrependChild(WordXml.W, "rPr");
        }

        internal OfficeXmlNode SettingsDocumentRoot => _ownedModel is { } model
            ? new OfficeXmlNode(model.Document, model.Document.Root)
            : default;

        /// <summary>
        /// Manages application related properties.
        /// </summary>
        public WordApplicationProperties ApplicationProperties {
            get => _applicationProperties ??= new WordApplicationProperties(this);
            internal set => _applicationProperties = value;
        }

        private WordApplicationProperties? _applicationProperties;

        internal OfficeXmlNode GetApplicationPropertiesRoot(bool create = false) {
            if (_ownedModel is { } model) {
                OfficeXmlNode root = model.ApplicationPropertiesRoot(create: false);
                if (root.Exists || !create) return root;
                if (IsOwnedReadOnly) throw new IOException("Cannot modify readonly container");
                return model.ApplicationPropertiesRoot(create: true);
            }
            return default;
        }


        /// <summary>
        /// Gets the core document properties: title, author, dates and the other built-in values.
        /// </summary>
        public OfficeDocumentProperties Properties => _properties ??= new OfficeDocumentProperties(new WordCorePropertyStore(this));

        private OfficeDocumentProperties? _properties;

        private WordCoverPageProperties? _coverPageProperties;

        /// <summary>
        /// Provides access to the cover page properties custom XML part used by built-in templates.
        /// </summary>
        public WordCoverPageProperties CoverPageProperties => _coverPageProperties ??= new WordCoverPageProperties(this);

        /// <summary>
        /// Gets the custom document properties. They are written when the document saves.
        /// </summary>
        public OfficeCustomPropertyCollection CustomProperties => _customPropertyCollection ??= new OfficeCustomPropertyCollection(new WordCustomPropertyStore(this));

        private OfficeCustomPropertyCollection? _customPropertyCollection;

        internal Dictionary<string, OfficeCustomProperty> CustomPropertyValues =>
            _customProperties ??= WordCustomProperties.Read(GetCustomPropertiesRoot());

        private Dictionary<string, OfficeCustomProperty>? _customProperties;

        internal bool HasLoadedCustomProperties => _customProperties != null;

        internal OfficeXmlNode GetCustomPropertiesRoot(bool create = false) {
            if (_ownedModel is { } model) {
                OfficeXmlNode root = model.CustomPropertiesRoot(create: false);
                if (root.Exists || !create) return root;
                if (IsOwnedReadOnly) throw new ArgumentException("Document is read only!");
                return model.CustomPropertiesRoot(create: true);
            }
            return default;
        }

        /// <summary>
        /// Document variables accessible via <see cref="WordFieldType.DocVariable"/> fields. Use
        /// <see cref="SetDocumentVariable"/> and <see cref="RemoveDocumentVariable"/> to change them.
        /// </summary>
        public IReadOnlyDictionary<string, string> DocumentVariables =>
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, string>(DocumentVariableValues);

        internal Dictionary<string, string> DocumentVariableValues {
            get {
                if (_documentVariables == null) {
                    var variables = new Dictionary<string, string>();
                    WordDocumentVariables.ReadInto(GetSettingsRoot(), variables);
                    _documentVariables = variables;
                }
                return _documentVariables;
            }
        }

        private Dictionary<string, string>? _documentVariables;

        internal bool HasLoadedDocumentVariables => _documentVariables != null;

        /// <summary>
        /// Bibliographic sources used in the document, keyed by tag. Use <see cref="AddBibliographySource"/> and
        /// <see cref="RemoveBibliographySource"/> to change them.
        /// </summary>
        public IReadOnlyDictionary<string, WordBibliographySource> BibliographySources =>
            new System.Collections.ObjectModel.ReadOnlyDictionary<string, WordBibliographySource>(BibliographySourceValues);

        internal Dictionary<string, WordBibliographySource> BibliographySourceValues =>
            (_bibliography ??= WordBibliography.Read(this)).Sources;

        internal WordBibliography? Bibliography => _bibliography;

        private WordBibliography? _bibliography;

        /// <summary>
        /// Provides basic statistics for the document.
        /// </summary>
        public WordDocumentStatistics Statistics {
            get => _statistics ??= new WordDocumentStatistics(this);
            internal set => _statistics = value;
        }

        private WordDocumentStatistics? _statistics;

        /// <summary>
        /// Gets the persistence policy selected when the document was created or loaded.
        /// </summary>
        public OfficeDocumentPersistenceMode PersistenceMode => _persistenceMode;

        /// <summary>
        /// When <c>true</c> the table of contents is flagged to update before saving.
        /// </summary>
        public bool AutoUpdateToc { get; set; }


        /// <summary>
        /// FileOpenAccess of the document
        /// </summary>
        public FileAccess FileOpenAccess => IsOwnedReadOnly ? FileAccess.Read : FileAccess.ReadWrite;

        /// <summary>Gets whether the document was loaded for reading or editing.</summary>
        public OfficeDocumentAccessMode AccessMode => FileOpenAccess == FileAccess.Read
            ? OfficeDocumentAccessMode.ReadOnly
            : OfficeDocumentAccessMode.ReadWrite;
    }
}
