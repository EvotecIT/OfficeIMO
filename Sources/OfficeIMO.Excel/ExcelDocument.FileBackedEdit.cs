using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.Utilities;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private bool _usesFileBackedPackage;

        /// <summary>True when the editable Open XML package is staged in a bounded temporary file instead of a byte array.</summary>
        public bool UsesFileBackedPackage => _usesFileBackedPackage;

        /// <summary>
        /// Opens an existing Open XML workbook through a temporary file-backed package. This path avoids buffering the
        /// complete source workbook and checks cancellation while copying. It does not replace the normal optimized load path.
        /// </summary>
        /// <remarks>
        /// The source file is not changed until <see cref="Save(ExcelSaveOptions?, System.Threading.CancellationToken)"/> is called, or disposal when
        /// <see cref="OfficeDocumentPersistenceMode.SaveOnDispose"/> is selected. XLS and XLSB projection remains available through
        /// <see cref="Load(string, ExcelLoadOptions?, CancellationToken)"/>.
        /// </remarks>
        internal static ExcelDocument OpenFileBacked(
            string filePath,
            ExcelLoadOptions? options = null,
            CancellationToken cancellationToken = default) {
            ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
            if (!File.Exists(filePath)) throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);

            string extension = Path.GetExtension(filePath);
            if (string.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase)
                || string.Equals(extension, ".xlsb", StringComparison.OrdinalIgnoreCase)) {
                throw new NotSupportedException("ExcelLoadOptions.FileBacked supports Open XML workbooks only. Load XLS and XLSB files without it.");
            }

            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "workbook");
            long? maximumBytes = ResolveInputLimit(resolved);
            long sourceLength = new FileInfo(filePath).Length;
            ValidateFileBackedSourceSize(sourceLength, maximumBytes, resolved);

            cancellationToken.ThrowIfCancellationRequested();
            FileStream? packageStream = null;
            try {
                packageStream = OfficeTemporaryFile.Create(
                    "OfficeIMO.Excel-Edit-",
                    extension.Length == 0 ? ".xlsx" : extension,
                    FileOptions.SequentialScan,
                    out _);
                using (var source = new FileStream(filePath, FileMode.Open, FileAccess.Read,
                    FileShare.ReadWrite | FileShare.Delete, 81920, FileOptions.SequentialScan)) {
                    CopyFileBackedSource(source, packageStream, maximumBytes, resolved, cancellationToken);
                }

                cancellationToken.ThrowIfCancellationRequested();
                if (resolved.PackageSecurity != null) {
                    packageStream.Position = 0;
                    OfficePackageSecurityInspector.Validate(packageStream, resolved.PackageSecurity);
                    cancellationToken.ThrowIfCancellationRequested();
                }

                packageStream.Position = 0;
                ExcelDocument document = OpenMaterializedFileBackedPackage(packageStream, filePath, resolved, cancellationToken);
                packageStream = null;
                return document;
            } catch {
                packageStream?.Dispose();
                throw;
            }
        }

        private static void CopyFileBackedSource(
            Stream source,
            Stream destination,
            long? maximumBytes,
            ExcelLoadOptions options,
            CancellationToken cancellationToken) {
            var buffer = new byte[81920];
            long total = 0;
            while (true) {
                cancellationToken.ThrowIfCancellationRequested();
                int read = source.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                total = checked(total + read);
                ValidateFileBackedSourceSize(total, maximumBytes, options);
                destination.Write(buffer, 0, read);
            }
            destination.Flush();
            destination.Position = 0;
            cancellationToken.ThrowIfCancellationRequested();
        }

        private static void ValidateFileBackedSourceSize(
            long sourceBytes,
            long? maximumBytes,
            ExcelLoadOptions options) {
            if (!maximumBytes.HasValue || sourceBytes <= maximumBytes.Value) return;
            if (options.PackageSecurity != null
                && maximumBytes.Value == options.PackageSecurity.MaxPackageBytes) {
                OfficePackageSecurityInspector.ValidateSourceSize(sourceBytes, options.PackageSecurity);
            }
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxInputBytes", maximumBytes.Value, sourceBytes,
                message: $"Workbook input contains {sourceBytes} bytes, exceeding MaxInputBytes ({maximumBytes.Value}).");
        }

        private bool TrySaveFileBackedPackageToFile(
            string targetPath,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            if (!_usesFileBackedPackage) return false;

            cancellationToken.ThrowIfCancellationRequested();
            PrepareWorkbookForSave(options);
            var carriageReturnParts = CollectLoadedCarriageReturnParts(ExcelPartRef.Workbook(this));
            var worksheetGrids = CollectLoadedWorksheetGrids();
            PackagePropertiesSnapshot properties = PackagePropertiesSnapshot.Capture(this);
            long temporaryLimit = ResolveFileBackedTemporaryPackageLimit(options);
            string temporaryPath = string.Empty;
            try {
                using (var stagedFile = CreateTemporarySaveFile(
                    targetPath,
                    FileOptions.SequentialScan,
                    out temporaryPath))
                using (var bounded = new ExcelBoundedSeekableStream(
                    stagedFile,
                    temporaryLimit,
                    leaveOpen: true,
                    cancellationToken)) {
                    CopyMaterializedPackage(bounded);
                }

                cancellationToken.ThrowIfCancellationRequested();
                if (carriageReturnParts.Count != 0 || worksheetGrids.Count != 0) {
                    string rewrittenPath = string.Empty;
                    try {
                        using (var stagedSource = new FileStream(
                            temporaryPath,
                            FileMode.Open,
                            FileAccess.Read,
                            FileShare.Read,
                            81920,
                            FileOptions.SequentialScan))
                        using (var rewrittenFile = CreateTemporarySaveFile(
                            targetPath,
                            FileOptions.SequentialScan,
                            out rewrittenPath))
                        using (var bounded = new ExcelBoundedSeekableStream(
                            rewrittenFile,
                            temporaryLimit,
                            leaveOpen: true,
                            cancellationToken)) {
                            RewritePackageWithOwnedParts(
                                stagedSource,
                                bounded,
                                carriageReturnParts,
                                worksheetGrids);
                        }

                        cancellationToken.ThrowIfCancellationRequested();
                        EnsureFileBackedTemporaryPackageWithinLimit(
                            rewrittenPath,
                            temporaryLimit);
                        string clonedPath = temporaryPath;
                        temporaryPath = rewrittenPath;
                        rewrittenPath = string.Empty;
                        DeleteFileIfExists(clonedPath);
                    } finally {
                        DeleteFileIfExists(rewrittenPath);
                    }
                }

                properties.ApplyTo(temporaryPath);
                EnsureFileBackedTemporaryPackageWithinLimit(temporaryPath, temporaryLimit);
                cancellationToken.ThrowIfCancellationRequested();
                ExcelPackageUtilities.NormalizeContentTypes(temporaryPath);
                EnsureFileBackedTemporaryPackageWithinLimit(temporaryPath, temporaryLimit);
                ThrowIfOpenXmlValidationFails(temporaryPath, options, cancellationToken);
                cancellationToken.ThrowIfCancellationRequested();

                ReplaceTargetFile(temporaryPath, targetPath, options);
                temporaryPath = string.Empty;
                // The staged file includes the owned grid. The temporary stream the live package still uses does not.
                _fileBackedPackageSnapshotIsStale |= worksheetGrids.Count != 0;
                MarkPackageClean(packageBytes: null);
                FilePath = targetPath;
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("File-backed package finalization avoided managed package materialization.");
                return true;
            } finally {
                DeleteFileIfExists(temporaryPath);
            }
        }

        private static long ResolveFileBackedTemporaryPackageLimit(ExcelSaveOptions? options) {
            long? limit = options == null
                ? ExcelSaveOptions.DefaultMaxTemporaryPackageBytes
                : options.MaxTemporaryPackageBytes;
            if (limit.HasValue && limit.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(ExcelSaveOptions.MaxTemporaryPackageBytes));
            }
            return limit ?? long.MaxValue;
        }

        private static void EnsureFileBackedTemporaryPackageWithinLimit(string path, long limit) {
            long length = new FileInfo(path).Length;
            if (length > limit) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(ExcelSaveOptions.MaxTemporaryPackageBytes), limit, length, message:
                    $"The file-backed Excel package exceeds MaxTemporaryPackageBytes ({limit}).");
            }
        }
    }
}
