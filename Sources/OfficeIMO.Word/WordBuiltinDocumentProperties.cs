using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides access to the built-in document properties such as title, creator and keywords.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordBuiltinDocumentProperties {
        private readonly WordDocument _document;

        /// <summary>
        /// Initializes a new instance of the <see cref="WordBuiltinDocumentProperties"/> class
        /// for the specified <see cref="WordDocument"/>.
        /// </summary>
        /// <param name="document">The document whose built-in properties are exposed.</param>
        public WordBuiltinDocumentProperties(WordDocument document) {
            _document = document;

            document.Properties = this;
        }
        /// <summary>
        /// Gets or sets the creator of the document.
        /// </summary>
        public string? Creator {
            get => Read<string>(WordCoreProperty.Creator);
            set => Write(WordCoreProperty.Creator, value);
        }
        /// <summary>
        /// Gets or sets the title of the document.
        /// </summary>
        public string? Title {
            get => Read<string>(WordCoreProperty.Title);
            set => Write(WordCoreProperty.Title, value);
        }
        /// <summary>
        /// Gets or sets the document description.
        /// </summary>
        public string? Description {
            get => Read<string>(WordCoreProperty.Description);
            set => Write(WordCoreProperty.Description, value);
        }
        /// <summary>
        /// Gets or sets the category of the document.
        /// </summary>
        public string? Category {
            get => Read<string>(WordCoreProperty.Category);
            set => Write(WordCoreProperty.Category, value);
        }
        /// <summary>
        /// A delimited set of keywords (tags) to support searching and indexing the Package and content.
        /// </summary>
        public string? Keywords {
            get => Read<string>(WordCoreProperty.Keywords);
            set => Write(WordCoreProperty.Keywords, value);
        }
        /// <summary>
        /// Gets or sets the document subject.
        /// </summary>
        public string? Subject {
            get => Read<string>(WordCoreProperty.Subject);
            set => Write(WordCoreProperty.Subject, value);
        }
        /// <summary>
        /// Gets or sets the document revision number.
        /// </summary>
        public string? Revision {
            get => Read<string>(WordCoreProperty.Revision);
            set => Write(WordCoreProperty.Revision, value);
        }
        /// <summary>
        /// Gets or sets the last user who modified the document.
        /// </summary>
        public string? LastModifiedBy {
            get => Read<string>(WordCoreProperty.LastModifiedBy);
            set => Write(WordCoreProperty.LastModifiedBy, value);
        }
        /// <summary>
        /// Gets or sets the document version.
        /// </summary>
        public string? Version {
            get => Read<string>(WordCoreProperty.Version);
            set => Write(WordCoreProperty.Version, value);
        }
        /// <summary>
        /// Gets or sets the creation date of the document.
        /// </summary>
        public DateTime? Created {
            get => Read<DateTime?>(WordCoreProperty.Created);
            set => Write(WordCoreProperty.Created, value);
        }
        /// <summary>
        /// Gets or sets the last modification date of the document.
        /// </summary>
        public DateTime? Modified {
            get => Read<DateTime?>(WordCoreProperty.Modified);
            set => Write(WordCoreProperty.Modified, value);
        }
        /// <summary>
        /// Gets or sets the last print date of the document.
        /// </summary>
        public DateTime? LastPrinted {
            get => Read<DateTime?>(WordCoreProperty.LastPrinted);
            set => Write(WordCoreProperty.LastPrinted, value);
        }

        private T? Read<T>(WordCoreProperty property) =>
            (_document._ownedModel ?? _document.DisposedReadModel) is { } model
                ? (T?)WordOwnedCoreProperties.Read(model, property)
                : default;

        private void Write<T>(WordCoreProperty property, T? value) {
            WordPackageModel model = _document.Model;
            if (_document.FileOpenAccess == FileAccess.Read) throw new IOException("Cannot modify readonly container");
            WordOwnedCoreProperties.Write(model, property, value);
        }
    }
}
