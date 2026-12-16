
using OfficeIMO.Drawing;
using OfficeIMO.Excel.Xlsb;

namespace OfficeIMO.Excel {
    /// <summary>Excel package type used when creating a workbook without a destination extension.</summary>
    public enum ExcelDocumentType {
        /// <summary>Standard XLSX workbook.</summary>
        Workbook,

        /// <summary>XLTX workbook template.</summary>
        Template,

        /// <summary>Macro-enabled XLSM workbook.</summary>
        MacroEnabledWorkbook,

        /// <summary>Macro-enabled XLTM workbook template.</summary>
        MacroEnabledTemplate,

        /// <summary>XLAM add-in workbook.</summary>
        AddIn
    }

    /// <summary>Controls creation and persistence of an Excel workbook.</summary>
    [PowerForge.Fluent.Fluent]
    public sealed partial class ExcelCreateOptions : DocumentCreateOptions {
        /// <summary>Controls the Open XML workbook type when no destination extension is available.</summary>
        public ExcelDocumentType DocumentType { get; set; } = ExcelDocumentType.Workbook;
    }

    /// <summary>Controls access, persistence, and package behavior when loading an Excel workbook.</summary>
    /// <remarks>
    /// Worksheet cells load on first use, and the <see cref="DocumentLoadOptions.OnReport"/> report adds each worksheet's
    /// findings as it is loaded, so read <see cref="OfficeConversionReport.Diagnostics"/> after reading the cells. For a
    /// complete check up front, call <see cref="ExcelDocument.ValidateDocument"/>, which parses every worksheet and reports
    /// structural errors.
    /// </remarks>
    public sealed partial class ExcelLoadOptions : DocumentLoadOptions {
        /// <summary>Cancellation for one snapshotted load, including buffering and native projection.</summary>
        internal CancellationToken LoadCancellationToken {
            get => _xlsbImportOptions?.CancellationToken ?? default;
            set => XlsbImportOptions.CancellationToken = value;
        }

        internal ExcelLoadOptions Snapshot() {
            var copy = (ExcelLoadOptions)MemberwiseClone();
            copy.PackageSecurity = PackageSecurity?.Snapshot();
            copy.PackageOptions = PackageOptions?.Snapshot();
            copy._xlsbImportOptions = _xlsbImportOptions?.Snapshot();
            copy.Headers = new Dictionary<string, string>(Headers, StringComparer.OrdinalIgnoreCase);
            copy.AllowedHosts = new HashSet<string>(AllowedHosts, StringComparer.OrdinalIgnoreCase);
            copy.AllowedContentTypes = new HashSet<string>(AllowedContentTypes, StringComparer.OrdinalIgnoreCase);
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
        public static ExcelLoadOptions UntrustedDefaults => new ExcelLoadOptions {
            PackageSecurity = OfficePackageSecurityOptions.UntrustedDefaults
        };

        /// <summary>
        /// Maximum workbook bytes buffered by load APIs. Default: 512 MiB. Set to null to disable this compatibility guard.
        /// </summary>
        public long? MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>Allows native XLS and XLSB projection into an XML workbook model. Default: true. False rejects those source families before secondary payload projection, including mislabeled input.</summary>
        public bool AllowBinaryProjection { get; set; } = true;

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }

        /// <summary>Provides optional resource limits and reporting controls for XLSB sources.</summary>
        private XlsbImportOptions? _xlsbImportOptions;
        internal XlsbImportOptions XlsbImportOptions {
            get => _xlsbImportOptions ??= new XlsbImportOptions();
            set => _xlsbImportOptions = value;
        }
    }

    /// <summary>Controls creation of a workbook from a template package.</summary>
    internal sealed class ExcelTemplateCreateOptions : DocumentCreateOptions {
        /// <summary>Controls whether an existing destination is replaced.</summary>
        public bool Overwrite { get; set; } = true;

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }
    }

}
