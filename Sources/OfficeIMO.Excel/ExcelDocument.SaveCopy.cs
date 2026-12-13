using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Saves an independent copy without changing this workbook's associated destination.</summary>
        /// <param name="filePath">Destination XLSX, XLSM, XLTX, XLTM, XLAM, XLS, or XLSB path.</param>
        /// <param name="options">Optional save policy settings.</param>
        public void SaveCopy(string filePath, ExcelSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            options = CopyForSave(options);
            SaveConflictPolicy(options, filePath);

            EnsureEarlyBiffOutputPath(filePath);
            ExcelFileFormat format = GetSaveCopyFormat(filePath);

            EnsureDestinationFileWritable(filePath);
            EnsureDirectoryWritable(filePath);
            byte[] bytes = PrepareSaveCopyBytes(filePath, format, options);
            CommitPreparedPackageToFile(filePath, bytes, options);
            signatures.Complete();
        }

        /// <summary>Asynchronously saves an independent copy without changing this workbook's associated destination.</summary>
        public async Task SaveCopyAsync(
            string filePath,
            ExcelSaveOptions? options = null,
            CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            options = CopyForSave(options);
            SaveConflictPolicy(options, filePath);
            EnsureEarlyBiffOutputPath(filePath);
            ExcelFileFormat format = GetSaveCopyFormat(filePath);
            EnsureDestinationFileWritable(filePath);
            EnsureDirectoryWritable(filePath);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] bytes = PrepareSaveCopyBytes(filePath, format, options);
            await CommitPreparedPackageToFileAsync(filePath, bytes, options, cancellationToken).ConfigureAwait(false);
            signatures.Complete();
        }

        /// <summary>Refuses a conversion destination whose extension Excel output does not cover.</summary>
        internal static void RequireDestination(string path) => OfficeDestinationFormat.Require(path, "Excel", WritableFormats);

        private static IEnumerable<OfficeFormatDescriptor> WritableFormats =>
            ExcelFormatCatalog.All.Where(static format => format.Generation == OfficeFormatGeneration.Modern || format.Extension == ".xls");

        /// <summary>The bytes <see cref="Save(string)"/> would write to <paramref name="path"/>, for a conversion that commits them itself.</summary>
        internal byte[] EncodeForPath(string path, ExcelSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            byte[] bytes = PrepareSaveCopyBytes(path, ResolvePathFormat(path), CopyForSave(options));
            signatures.Complete();
            return bytes;
        }

        private static ExcelFileFormat GetSaveCopyFormat(string filePath) {
            string extension = Path.GetExtension(filePath);
            if (string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xlsx;
            if (string.Equals(extension, ".xlsm", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xlsx;
            if (string.Equals(extension, ".xltx", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xlsx;
            if (string.Equals(extension, ".xltm", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xlsx;
            if (string.Equals(extension, ".xlam", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xlsx;
            if (string.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xls;
            if (string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.Xlsb;
            if (!ExcelDocumentLoadRouting.HasLegacyBinaryExcelExtension(filePath)) OfficeDestinationFormat.RequireOwn(filePath, "Excel", WritableFormats);
            throw new NotSupportedException("SaveCopy supports .xlsx, .xlsm, .xltx, .xltm, .xlam, .xls, and .xlsb destinations.");
        }

        private byte[] PrepareSaveCopyBytes(string filePath, ExcelFileFormat format, ExcelSaveOptions? options) {
            if (SavesStrict(options, filePath, format)) {
                BeginSave();
                ExcelDocumentType strictOriginalType = ReadOpenDocumentType();
                try {
                    AlignSpreadsheetDocumentTypeWithFilePath(filePath);
                    return CreateStrictPackage(options ?? new ExcelSaveOptions(), filePath, out _);
                } finally {
                    RestoreOpenDocumentType(strictOriginalType);
                }
            }
            if (format != ExcelFileFormat.Xlsx) {
                return ToBytes(format, options);
            }

            BeginSave();
            ExcelSaveOptions? copyOptions = options?.Clone();
            if (copyOptions != null) {
                copyOptions.Format = format;
                // Validation reads the completed copy and does not participate in preparing its content.
                copyOptions.ValidatePackage = false;
            }
            if (SourceFormat == ExcelFileFormat.Xlsx && ResolveSavePassword(copyOptions) == null
                && TryPrepareDeferredSave(copyOptions, filePath, CancellationToken.None, out byte[] bytes, out _, copy: true)) {
                ThrowIfOpenXmlValidationFails(bytes, options);
                return bytes;
            }

            ExcelDocumentType originalType = ReadOpenDocumentType();
            bool containsMacroContent = HasMacros
                || originalType == ExcelDocumentType.MacroEnabledWorkbook
                || originalType == ExcelDocumentType.MacroEnabledTemplate;
            EnsureMacroCompatibleCopy(containsMacroContent, filePath);
            try {
                AlignSpreadsheetDocumentTypeWithFilePath(filePath);
                return ToBytes(format, options);
            } finally {
                RestoreOpenDocumentType(originalType);
            }
        }
    }
}
