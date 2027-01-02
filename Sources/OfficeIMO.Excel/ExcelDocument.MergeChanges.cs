using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Combines this workbook with changes someone else made to a copy of it. Changes to different sheets and different
        /// cells, and a new value and a new format of one cell, are put together in a new workbook, which the caller owns.
        /// None of the three workbooks is changed. Excel calculates the result when it opens it; call
        /// <see cref="Calculate()"/> to do it here.
        /// </summary>
        /// <param name="ancestor">The version both started from.</param>
        /// <param name="incoming">The other changed version.</param>
        /// <param name="cancellationToken">Cancels the merge.</param>
        /// <exception cref="OfficeMergeConflictException">Both versions changed the same content, or one inserted, removed or sorted rows or columns that the other's changes depend on; the exception lists every place.</exception>
        public ExcelDocument MergeChanges(ExcelDocument ancestor, ExcelDocument incoming, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(ancestor);
            ArgumentNullException.ThrowIfNull(incoming);
            byte[] Bytes(ExcelDocument workbook) {
                if (workbook.FileOpenAccess != FileAccess.Read) return workbook.ToBytes(new ExcelSaveOptions { Password = null }, cancellationToken);
                // A workbook opened read-only can't be saved, but it can be read.
                using Stream snapshot = workbook.CapturePackageSnapshot();
                using var bytes = new MemoryStream();
                snapshot.CopyTo(bytes);
                return bytes.ToArray();
            }
            using ExcelDocument formulas = Create(new MemoryStream());
            ExcelSheet sheet = formulas.AddSheet("Formulas");
            var format = new ExcelMergeFormat((formula, rows, columns) => sheet.TranslateSharedFormula(formula, rows, columns));
            return Load(new MemoryStream(OfficePackageMerge.Run(format, Bytes(ancestor), Bytes(this), Bytes(incoming), cancellationToken)));
        }
    }
}
