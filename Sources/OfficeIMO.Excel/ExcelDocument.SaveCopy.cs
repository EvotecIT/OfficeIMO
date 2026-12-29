using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>Refuses a conversion destination whose extension Excel output does not cover.</summary>
        internal static void RequireDestination(string path) => OfficeDestinationFormat.Require(path, "Excel", WritableFormats);

        // XML Spreadsheet 2003 sits outside the catalog of Excel file formats but Save and SaveCopy write it for .xml paths.
        private static IEnumerable<OfficeFormatDescriptor> WritableFormats =>
            ExcelFormatCatalog.All.Where(static format => format.Generation == OfficeFormatGeneration.Modern || format.Extension == ".xls")
                .Append(ExcelFormatCatalog.SpreadsheetMl2003);

        /// <summary>The bytes <see cref="Save(string, ExcelSaveOptions?, System.Threading.CancellationToken)"/> would write to <paramref name="path"/>, for a conversion that commits them itself.</summary>
        internal byte[] EncodeForPath(string path, ExcelSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            using SaveReportScope saving = BeginSaveReport(CancellationToken.None);
            ExcelFinishedPackage package = PrepareSaveCopy(path, ResolvePathFormat(path), CopyForSave(options), CancellationToken.None);
            byte[] bytes;
            try {
                bytes = package.GetHeldBytes();
            } finally {
                package.EndHold();
            }
            signatures.Complete();
            options?.OnReport?.Invoke(saving.Report.ToPath(path, Sheets.Count));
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
            if (string.Equals(extension, ".xml", StringComparison.OrdinalIgnoreCase)) return ExcelFileFormat.SpreadsheetMl2003;
            if (!ExcelDocumentLoadRouting.HasLegacyBinaryExcelExtension(filePath)) OfficeDestinationFormat.RequireOwn(filePath, "Excel", WritableFormats);
            throw new NotSupportedException("SaveCopy supports .xlsx, .xlsm, .xltx, .xltm, .xlam, .xls, .xlsb and .xml destinations.");
        }

        /// <summary>Builds the file a copy holds. The caller ends the hold on it after writing it.</summary>
        private ExcelFinishedPackage PrepareSaveCopy(string filePath, ExcelFileFormat format, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (SavesStrict(options, filePath, format)) {
                BeginSave();
                ExcelDocumentType strictOriginalType = ReadOpenDocumentType();
                try {
                    AlignSpreadsheetDocumentTypeWithFilePath(filePath);
                    return ExcelFinishedPackage.Hold(CreateStrictPackage(options ?? new ExcelSaveOptions(), filePath, out _, cancellationToken));
                } finally {
                    RestoreOpenDocumentType(strictOriginalType);
                }
            }
            if (format != ExcelFileFormat.Xlsx) {
                return ExcelFinishedPackage.Hold(ToBytes(format, options, cancellationToken));
            }

            BeginSave();
            ExcelSaveOptions? copyOptions = options?.Clone();
            if (copyOptions != null) {
                copyOptions.Format = format;
                // Validation reads the completed copy and does not participate in preparing its content.
                copyOptions.ValidatePackage = false;
            }
            if (SourceFormat == ExcelFileFormat.Xlsx && ResolveSavePassword(copyOptions) == null
                && TryPrepareDeferredSave(copyOptions, filePath, cancellationToken, out ExcelFinishedPackage package, out _, copy: true)) {
                try {
                    if (options?.ValidatePackage == true) ThrowIfOpenXmlValidationFails(package.GetHeldBytes(), options);
                } catch {
                    package.EndHold();
                    throw;
                }
                return package;
            }

            ExcelDocumentType originalType = ReadOpenDocumentType();
            bool containsMacroContent = HasVbaProject
                || originalType == ExcelDocumentType.MacroEnabledWorkbook
                || originalType == ExcelDocumentType.MacroEnabledTemplate;
            EnsureMacroCompatibleCopy(containsMacroContent, filePath);
            try {
                AlignSpreadsheetDocumentTypeWithFilePath(filePath);
                return ExcelFinishedPackage.Hold(ToBytes(format, options, cancellationToken));
            } finally {
                RestoreOpenDocumentType(originalType);
            }
        }
    }
}
