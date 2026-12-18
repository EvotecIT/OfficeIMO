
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
    public sealed partial class ExcelCreateOptions : OfficeCreateOptions {
        /// <summary>Controls the Open XML workbook type when no destination extension is available.</summary>
        public ExcelDocumentType DocumentType { get; set; } = ExcelDocumentType.Workbook;
    }

    /// <summary>Controls access, persistence, and package behavior when loading an Excel workbook.</summary>
    /// <remarks>
    /// Worksheet cells load on first use, and the <see cref="OfficeLoadOptions.OnReport"/> report adds each worksheet's
    /// findings as it is loaded, so read <see cref="OfficeConversionReport.Diagnostics"/> after reading the cells. For a
    /// complete check up front, call <see cref="ExcelDocument.ValidateDocument"/>, which parses every worksheet and reports
    /// structural errors.
    /// </remarks>
    public sealed partial class ExcelLoadOptions : OfficeLoadOptions {
        /// <summary>Cancellation for one snapshotted load, including buffering and native projection.</summary>
        internal CancellationToken LoadCancellationToken {
            get => _xlsbImportOptions?.CancellationToken ?? default;
            set => XlsbImportOptions.CancellationToken = value;
        }

        /// <summary>Returns an independent copy, so one call can change it without changing the options another call uses.</summary>
        public ExcelLoadOptions Clone() => Snapshot();

        internal ExcelLoadOptions Snapshot() {
            var copy = (ExcelLoadOptions)MemberwiseClone();
            copy.PackageSecurity = PackageSecurity?.Snapshot();
            copy.PackageOptions = PackageOptions?.Snapshot();
            copy._xlsbImportOptions = _xlsbImportOptions?.Snapshot();
            copy._legacyImport = _legacyImport?.Clone();
            if (_remote != null) copy._remote = CopyRemote(_remote);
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
        /// Maximum workbook bytes buffered by load APIs. Default: 512 MiB. Must be greater than zero.
        /// </summary>
        public long MaxInputBytes { get; set; } = DefaultMaxInputBytes;

        /// <summary>
        /// What happens when the editable workbook cannot carry all of a legacy (<c>.xls</c>, <c>.xlsb</c>, XML Spreadsheet 2003)
        /// source. <see cref="OfficeLossPolicy.Report"/>, the default, loads the workbook and lists the loss in the load report;
        /// <see cref="OfficeLossPolicy.Fail"/> refuses the load with <see cref="OfficeConversionException"/>.
        /// </summary>
        public OfficeLossPolicy LossPolicy { get; set; }

        private static OfficeRemoteLoadOptions CopyRemote(OfficeRemoteLoadOptions source) {
            var copy = new OfficeRemoteLoadOptions {
                MaxResponseBytes = source.MaxResponseBytes,
                Timeout = source.Timeout,
                MaxRedirects = source.MaxRedirects,
                AllowPrivateNetworkAddresses = source.AllowPrivateNetworkAddresses,
                UserAgent = source.UserAgent
            };
            foreach (string host in source.AllowedHosts) copy.AllowedHosts.Add(host);
            foreach (KeyValuePair<string, string> header in source.Headers) copy.Headers[header.Key] = header.Value;
            foreach (string type in source.AllowedContentTypes) copy.AllowedContentTypes.Add(type);
            return copy;
        }

        /// <summary>Allows native XLS and XLSB projection into an XML workbook model. Default: true. False rejects those source families before secondary payload projection, including mislabeled input.</summary>
        public bool AllowBinaryProjection { get; set; } = true;

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }

        private Legacy.SpreadsheetImportOptions? _legacyImport;

        // The Reader keeps legacy spreadsheets behind their own handler registration.
        internal bool ImportsLegacySpreadsheetFormats { get; set; } = true;

        /// <summary>
        /// Settings for Lotus 1-2-3, Quattro Pro, Multiplan, Microsoft Works, SYLK and DIF sources: a format hint for a weak or
        /// damaged file, whether salvage-quality recovery is refused, resource limits and the SYLK/DIF text encoding.
        /// Such a source opens as a new workbook that is not associated with the original file, so saving needs an
        /// explicit XLSX destination. Its import findings come back in the load report.
        /// </summary>
        public Legacy.SpreadsheetImportOptions LegacyImport {
            get => _legacyImport ??= new Legacy.SpreadsheetImportOptions();
            set => _legacyImport = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Provides optional resource limits and reporting controls for XLSB sources.</summary>
        private XlsbImportOptions? _xlsbImportOptions;
        internal XlsbImportOptions XlsbImportOptions {
            get => _xlsbImportOptions ??= new XlsbImportOptions();
            set => _xlsbImportOptions = value;
        }
    }

    /// <summary>Controls creation of a workbook from a template package.</summary>
    internal sealed class ExcelTemplateCreateOptions : OfficeCreateOptions {
        /// <summary>Controls whether an existing destination is replaced.</summary>
        public bool Overwrite { get; set; } = true;

        /// <summary>Provides optional low-level Open XML package settings.</summary>
        public OfficeOpenXmlPackageOptions? PackageOptions { get; set; }
    }

}
