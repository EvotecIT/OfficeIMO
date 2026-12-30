using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    /// <summary>Word package type used when creating a document without a destination extension.</summary>
    public enum WordDocumentType {
        /// <summary>Standard DOCX document.</summary>
        Document,

        /// <summary>DOTX template.</summary>
        Template,

        /// <summary>Macro-enabled DOCM document.</summary>
        MacroEnabledDocument,

        /// <summary>Macro-enabled DOTM template.</summary>
        MacroEnabledTemplate
    }

    /// <summary>Controls creation and persistence of a Word document.</summary>
    public sealed partial class WordCreateOptions : OfficeCreateOptions {
        /// <summary>Controls the Open XML package type when no destination extension is available.</summary>
        public WordDocumentType DocumentType { get; set; } = WordDocumentType.Document;
    }

    /// <summary>Controls access, persistence, and package behavior when loading a Word document.</summary>
    public sealed partial class WordLoadOptions : OfficeLoadOptions {
        /// <summary>Returns an independent copy, so one call can change it without changing the options another call uses.</summary>
        public WordLoadOptions Clone() => Snapshot();

        internal WordLoadOptions Snapshot() {
            var copy = (WordLoadOptions)MemberwiseClone();
            copy.PackageSecurity = PackageSecurity?.Snapshot();
            copy.PackageOptions = PackageOptions?.Snapshot();
            copy._legacyImport = _legacyImport?.Clone();
            return copy;
        }

        /// <summary>
        /// Package resource limits and active-content policy. Null accepts any content and refuses only a package that unpacks to
        /// more than 1 GiB and more than 200 times its size.
        /// </summary>
        public OfficePackageSecurityOptions? PackageSecurity { get; set; }

        /// <summary>Captures same-source structural package observations during the load without executing content.</summary>
        public bool CaptureSourcePackageSecurity { get; set; }

        /// <summary>Default maximum complete source size (512 MiB).</summary>
        public static long DefaultMaxInputBytes => 512L * 1024L * 1024L;

        /// <summary>Creates bounded options that reject active, embedded, and externally linked package content.</summary>
        public static WordLoadOptions UntrustedDefaults => new WordLoadOptions {
            PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults,
            MaxLegacyInputBytes = 64 * 1024 * 1024,
            MaxDecodedImageBytes = 64 * 1024 * 1024,
            MaxDecodedCharacters = 16 * 1024 * 1024,
            MaxParagraphPropertyWorkBytes = 64 * 1024 * 1024
        };

        /// <summary>
        /// Maximum number of source bytes accepted before Word package parsing begins.
        /// </summary>
        public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>Allows native binary DOC and legacy word-processor projection into an Open XML model. Default: true. False rejects those source families before picture projection, including mislabeled input.</summary>
        public bool AllowLegacyProjection { get; set; } = true;

        private Legacy.WordProcessorImportOptions? _legacyImport;

        // The Reader keeps legacy word processors behind their own handler registration.
        internal bool ImportsWordProcessorFormats { get; set; } = true;

        /// <summary>
        /// Settings for WordPerfect, WordStar, Ami Pro, Lotus Word Pro, Microsoft Works, Windows Write and Word for DOS
        /// sources: a format hint for a weak or damaged file, whether salvage-quality recovery is refused and resource limits.
        /// Such a source opens as a new document that is not associated with the original file, so saving needs an
        /// explicit DOCX destination. Its import findings come back in the load report.
        /// </summary>
        public Legacy.WordProcessorImportOptions LegacyImport {
            get => _legacyImport ??= new Legacy.WordProcessorImportOptions();
            set => _legacyImport = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Replaces existing styles with OfficeIMO defaults when the document is editable.</summary>
        public bool OverrideStyles { get; set; }

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }
    }
}
