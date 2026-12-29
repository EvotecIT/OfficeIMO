namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// A content-types correction found at load that leaves every part's content type as it was. The package reads
        /// the same without it, so it is applied only when the package is first needed as it will be saved.
        /// </summary>
        private sealed class DeferredContentTypes {
            internal DeferredContentTypes(byte[] package, byte[] contentTypes) {
                Package = package;
                ContentTypes = contentTypes;
            }

            internal byte[] Package { get; }
            internal byte[] ContentTypes { get; }
        }

        private DeferredContentTypes? _deferredContentTypes;

        /// <summary>
        /// Applies a deferred content-types correction to every field that still holds the loaded package, so the
        /// document then holds exactly the package an eager correction would have produced.
        /// </summary>
        private void ApplyDeferredContentTypes() {
            DeferredContentTypes? pending = Volatile.Read(ref _deferredContentTypes);
            if (pending == null) return;
            lock (pending) {
                if (!ReferenceEquals(_deferredContentTypes, pending)) return;
                // Saves and edits replace these fields; once none holds the loaded package, nothing is left to correct.
                if (Volatile.Read(ref _ownedWorkbookSnapshot)?.IsHeldIn(pending.Package) != true
                    && _unchangedPackageValue?.IsHeldIn(pending.Package) != true
                    && _packageBaselineValue?.IsHeldIn(pending.Package) != true) {
                    Volatile.Write(ref _deferredContentTypes, null);
                    return;
                }
                // The load already opened this package with the same splicer, so the rebuild cannot meet a new shape.
                byte[] corrected = Utilities.ExcelPackageUtilities.TryBuildWithContentTypes(pending.Package, pending.ContentTypes)
                    ?? throw new InvalidDataException("The loaded workbook package could not be rebuilt with its corrected content types.");
                var package = new ExcelFinishedPackage(corrected);
                if (Volatile.Read(ref _ownedWorkbookSnapshot)?.IsHeldIn(pending.Package) == true) Volatile.Write(ref _ownedWorkbookSnapshot, package);
                if (_unchangedPackageValue?.IsHeldIn(pending.Package) == true) _unchangedPackageValue = package;
                if (_packageBaselineValue?.IsHeldIn(pending.Package) == true) _packageBaselineValue = package;
                Volatile.Write(ref _deferredContentTypes, null);
                // The directory read at load belongs to the replaced package.
                if (_deferredWorkbook is { } workbook) workbook.Archive = null;
            }
        }
    }
}
