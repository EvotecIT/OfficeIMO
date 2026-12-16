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
    public sealed partial class WordCreateOptions : DocumentCreateOptions {
        /// <summary>Controls the Open XML package type when no destination extension is available.</summary>
        public WordDocumentType DocumentType { get; set; } = WordDocumentType.Document;
    }

    /// <summary>Controls access, persistence, and package behavior when loading a Word document.</summary>
    public sealed partial class WordLoadOptions : DocumentLoadOptions {
        /// <summary>Returns an independent copy, so one call can change it without changing the options another call uses.</summary>
        public WordLoadOptions Clone() => Snapshot();

        internal WordLoadOptions Snapshot() {
            var copy = (WordLoadOptions)MemberwiseClone();
            copy.PackageSecurity = PackageSecurity?.Snapshot();
            copy.PackageOptions = PackageOptions?.Snapshot();
            return copy;
        }

        /// <summary>
        /// Package resource limits and active-content policy. Null keeps the default package handling.
        /// </summary>
        public OfficePackageSecurityOptions? PackageSecurity { get; set; }

        /// <summary>Captures same-source structural package observations during the load without executing content.</summary>
        public bool CaptureSourcePackageSecurity { get; set; }

        /// <summary>Default maximum complete source size (512 MiB).</summary>
        public static long DefaultMaxInputBytes => 512L * 1024L * 1024L;

        /// <summary>Creates bounded options that reject active, embedded, and externally linked package content.</summary>
        public static WordLoadOptions UntrustedDefaults => new WordLoadOptions {
            PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults
        };

        /// <summary>
        /// Maximum number of source bytes accepted before Word package parsing begins.
        /// </summary>
        public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>Allows native binary DOC projection into an Open XML model. Default: true. False rejects that source family before picture projection, including mislabeled input.</summary>
        public bool AllowLegacyProjection { get; set; } = true;

        /// <summary>Replaces existing styles with OfficeIMO defaults when the document is editable.</summary>
        public bool OverrideStyles { get; set; }

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }
    }
}
