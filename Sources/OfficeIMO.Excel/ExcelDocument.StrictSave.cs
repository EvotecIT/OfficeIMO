using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Set while the Transitional save that a Strict save translates runs, so that save stays Transitional.
        private bool _stagingStrictSave;
        // The file a Strict save last wrote, so a later Save() of that file without options, the save on dispose
        // included, writes Strict again instead of overwriting it with Transitional output.
        private string? _strictSavedFilePath;

        /// <summary>
        /// Whether this save writes Strict Open XML: when the options ask for it, or when the workbook was loaded in its
        /// Strict form, so parts the edit added follow the rest of the package. Deferred and created workbooks are
        /// Transitional, so their save does not look at the workbook part.
        /// </summary>
        private bool SavesStrict(ExcelSaveOptions? options, string? path = null, ExcelFileFormat format = ExcelFileFormat.Xlsx) {
            if (_stagingStrictSave) return false;
            if (options?.StrictOpenXml == true) return true;
            if (options == null && path != null && _strictSavedFilePath != null && SameFilePath(path, _strictSavedFilePath)) return true;
            if (IsPackageDeferred || _deferredCreated || format != ExcelFileFormat.Xlsx
                || (options != null && options.Format != ExcelFileFormat.Xlsx)
                || (path != null && (ExcelDocumentLoadRouting.HasLegacyXlsExtension(path) || ExcelDocumentLoadRouting.HasXlsbExtension(path)))) {
                return false;
            }
            OfficeXmlNode root = OpenWorkbookPartOrNone.Root;
            return root.Tree is { } tree && OfficeXmlNamespaces.IsStrictUriId(tree.UriIdOf(root.Node));
        }

        /// <summary>
        /// Writes the workbook through the normal Transitional save, then translates the package to Strict Open XML and
        /// encrypts it when the save has a password. The document state follows the Transitional save.
        /// </summary>
        private byte[] CreateStrictPackage(ExcelSaveOptions options, string? path, out string? password, CancellationToken cancellationToken) {
            if (options.Format != ExcelFileFormat.Xlsx || (path != null && (ExcelDocumentLoadRouting.HasLegacyXlsExtension(path)
                    || ExcelDocumentLoadRouting.HasXlsbExtension(path)))) {
                throw new NotSupportedException("Strict Open XML applies to XLSX-family workbooks; XLS and XLSB have no Strict form.");
            }

            password = ResolveSavePassword(options);
            ExcelSaveOptions transitional = options.Clone();
            transitional.StrictOpenXml = false;
            transitional.Password = null;
            // Translating changes the size, so MaxOutputBytes is checked on the Strict package.
            transitional.MaxOutputBytes = long.MaxValue;
            byte[] package;
            using (var stage = new MemoryStream()) {
                _stagingStrictSave = true;
                try {
                    Save(stage, transitional, cancellationToken);
                } finally {
                    _stagingStrictSave = false;
                }
                package = ExcelStrictPackage.Translate(stage.ToArray());
            }
            return password == null ? package : OfficeEncryption.EncryptPackage(package, password);
        }

        private static bool SameFilePath(string left, string right) {
            try {
                return string.Equals(Path.GetFullPath(left), Path.GetFullPath(right),
                    Path.DirectorySeparatorChar == '\\' ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal);
            } catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException) {
                return false;
            }
        }

        private void SaveStrictToStream(Stream destination, ExcelSaveOptions options, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
            byte[] package = CreateStrictPackage(options, path: null, out string? password, cancellationToken);
            WriteFinishedPackage(destination, new ArraySegment<byte>(package), options, cancellationToken);
            if (destination.CanSeek) destination.Seek(0, SeekOrigin.Begin);
            if (password != null) DisableImplicitPersistenceAfterEncryptedSave(destination);
        }

        private void SaveStrictToFile(string? filePath, ExcelSaveOptions options, CancellationToken cancellationToken) {
            BeginSave();
            string path = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call Save(Stream).");
            EnsureDestinationFileWritable(path);
            EnsureDirectoryWritable(path);
            AlignSpreadsheetDocumentTypeWithFilePath(path);
            byte[] package = CreateStrictPackage(options, path, out string? password, cancellationToken);
            CommitPreparedPackageToFile(path, package, options, cancellationToken);
            FilePath = path;
            _strictSavedFilePath = Path.GetFullPath(path);
            if (password != null) {
                // As with the Transitional encrypted save: a later Save() of this file keeps it encrypted.
                _loadedPassword = password;
                DisableImplicitPersistenceAfterEncryptedSave();
            }
        }
    }
}
