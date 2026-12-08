using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        // Set while the Transitional save that a Strict save translates runs, so that save stays Transitional.
        private bool _stagingStrictSave;

        /// <summary>
        /// Whether this save writes Strict Open XML: when the options ask for it, or when the workbook was loaded in its
        /// Strict form, so parts the edit added follow the rest of the package. Deferred and created workbooks are
        /// Transitional, so their save does not look at the workbook part.
        /// </summary>
        private bool SavesStrict(ExcelSaveOptions? options, string? path = null, ExcelFileFormat format = ExcelFileFormat.Xlsx) {
            if (_stagingStrictSave) return false;
            if (options?.StrictOpenXml == true) return true;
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
        private byte[] CreateStrictPackage(ExcelSaveOptions options, string? path) {
            if (options.Format != ExcelFileFormat.Xlsx || (path != null && (ExcelDocumentLoadRouting.HasLegacyXlsExtension(path)
                    || ExcelDocumentLoadRouting.HasXlsbExtension(path)))) {
                throw new NotSupportedException("Strict Open XML applies to XLSX-family workbooks; XLS and XLSB have no Strict form.");
            }

            string? password = ResolveSavePassword(options);
            ExcelSaveOptions transitional = options.Clone();
            transitional.StrictOpenXml = false;
            transitional.Password = null;
            byte[] package;
            using (var stage = new MemoryStream()) {
                _stagingStrictSave = true;
                try {
                    Save(stage, transitional);
                } finally {
                    _stagingStrictSave = false;
                }
                package = ExcelStrictPackage.Translate(stage.ToArray());
            }
            return password == null ? package : OfficeEncryption.EncryptPackage(package, password);
        }

        private void SaveStrictToStream(Stream destination, ExcelSaveOptions options) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
            byte[] package = CreateStrictPackage(options, path: null);
            PrepareDestinationStreamForWrite(destination);
            destination.Write(package, 0, package.Length);
            try { destination.Flush(); } catch (NotSupportedException) { }
            if (destination.CanSeek) destination.Seek(0, SeekOrigin.Begin);
        }

        private void SaveStrictToFile(string? filePath, ExcelSaveOptions options) {
            EnsureWritableForSave();
            string path = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call Save(Stream).");
            EnsureDestinationFileWritable(path);
            EnsureDirectoryWritable(path);
            AlignSpreadsheetDocumentTypeWithFilePath(path);
            byte[] package = CreateStrictPackage(options, path);
            OfficeFileCommit.WriteAllBytes(path, package);
            FilePath = path;
        }
    }
}
