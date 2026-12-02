using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>
    /// Provides access to the built-in document properties such as title, creator and keywords.
    /// </summary>
    public class WordBuiltinDocumentProperties {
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
            get => Read(WordCoreProperty.Creator, static package => package.PackageProperties.Creator);
            set => Write(WordCoreProperty.Creator, value, static (package, next) => package.PackageProperties.Creator = next);
        }
        /// <summary>
        /// Gets or sets the title of the document.
        /// </summary>
        public string? Title {
            get => Read(WordCoreProperty.Title, static package => package.PackageProperties.Title);
            set => Write(WordCoreProperty.Title, value, static (package, next) => package.PackageProperties.Title = next);
        }
        /// <summary>
        /// Gets or sets the document description.
        /// </summary>
        public string? Description {
            get => Read(WordCoreProperty.Description, static package => package.PackageProperties.Description);
            set => Write(WordCoreProperty.Description, value, static (package, next) => package.PackageProperties.Description = next);
        }
        /// <summary>
        /// Gets or sets the category of the document.
        /// </summary>
        public string? Category {
            get => Read(WordCoreProperty.Category, static package => package.PackageProperties.Category);
            set => Write(WordCoreProperty.Category, value, static (package, next) => package.PackageProperties.Category = next);
        }
        /// <summary>
        /// A delimited set of keywords (tags) to support searching and indexing the Package and content.
        /// </summary>
        public string? Keywords {
            get => Read(WordCoreProperty.Keywords, static package => package.PackageProperties.Keywords);
            set => Write(WordCoreProperty.Keywords, value, static (package, next) => package.PackageProperties.Keywords = next);
        }
        /// <summary>
        /// Gets or sets the document subject.
        /// </summary>
        public string? Subject {
            get => Read(WordCoreProperty.Subject, static package => package.PackageProperties.Subject);
            set => Write(WordCoreProperty.Subject, value, static (package, next) => package.PackageProperties.Subject = next);
        }
        /// <summary>
        /// Gets or sets the document revision number.
        /// </summary>
        public string? Revision {
            get => Read(WordCoreProperty.Revision, static package => package.PackageProperties.Revision);
            set => Write(WordCoreProperty.Revision, value, static (package, next) => package.PackageProperties.Revision = next);
        }
        /// <summary>
        /// Gets or sets the last user who modified the document.
        /// </summary>
        public string? LastModifiedBy {
            get => Read(WordCoreProperty.LastModifiedBy, static package => package.PackageProperties.LastModifiedBy);
            set => Write(WordCoreProperty.LastModifiedBy, value, static (package, next) => package.PackageProperties.LastModifiedBy = next);
        }
        /// <summary>
        /// Gets or sets the document version.
        /// </summary>
        public string? Version {
            get => Read(WordCoreProperty.Version, static package => package.PackageProperties.Version);
            set => Write(WordCoreProperty.Version, value, static (package, next) => package.PackageProperties.Version = next);
        }
        /// <summary>
        /// Gets or sets the creation date of the document.
        /// </summary>
        public DateTime? Created {
            get => Read(WordCoreProperty.Created, static package => package.PackageProperties.Created);
            set => Write(WordCoreProperty.Created, value, static (package, next) => package.PackageProperties.Created = next);
        }
        /// <summary>
        /// Gets or sets the last modification date of the document.
        /// </summary>
        public DateTime? Modified {
            get => Read(WordCoreProperty.Modified, static package => package.PackageProperties.Modified);
            set => Write(WordCoreProperty.Modified, value, static (package, next) => package.PackageProperties.Modified = next);
        }
        /// <summary>
        /// Gets or sets the last print date of the document.
        /// </summary>
        public DateTime? LastPrinted {
            get => Read(WordCoreProperty.LastPrinted, static package => package.PackageProperties.LastPrinted);
            set => Write(WordCoreProperty.LastPrinted, value, static (package, next) => package.PackageProperties.LastPrinted = next);
        }

        private T? Read<T>(WordCoreProperty property, Func<WordprocessingDocument, T?> readSdk) =>
            _document._ownedModel is { } model
                ? (T?)WordOwnedCoreProperties.Read(model, property)
                : readSdk(_document._wordprocessingDocument);

        private void Write<T>(WordCoreProperty property, T? value, Action<WordprocessingDocument, T?> writeSdk) {
            if (_document._ownedModel is { } model) {
                if (_document.FileOpenAccess == FileAccess.Read) throw new IOException("Cannot modify readonly container");
                WordOwnedCoreProperties.Write(model, property, value);
            } else {
                writeSdk(_document._wordprocessingDocument, value);
            }
        }
    }
}
