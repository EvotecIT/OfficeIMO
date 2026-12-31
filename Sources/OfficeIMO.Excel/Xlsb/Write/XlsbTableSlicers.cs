using System.IO.Compression;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;

namespace OfficeIMO.Excel.Xlsb.Write;

/// <summary>Finds the table columns that slicers of a loaded workbook filter when those slicers could not be read, so that a rewrite copies them from the source.</summary>
internal static class XlsbTableSlicers {
    private const int BrtBeginTableSlicerCache = 2077;

    /// <summary>Whether a slicer filters the table by one of the columns with these ids, or by any column when there are none given.</summary>
    internal static bool Filter(XlsbWorkbook source, uint table, ICollection<uint>? columns = null) {
        if (!source.HasUndecodedFilterControls) return false;
        using var archive = new ZipArchive(new MemoryStream(source.OriginalPackageBytes, writable: false), ZipArchiveMode.Read);
        if (!XlsbPackageDetector.TryFindWorkbookPart(archive, out string? workbookPart)) return false;
        var parts = new XlsbPackagePartReader(archive, new XlsbImportOptions { MaxPartBytes = source.MaxPartBytes, MaxPackageBytes = source.MaxPackageBytes });
        var budget = new XlsbRecordReadBudget(source.MaxRecordCount);
        foreach (XlsbPackageRelationship relationship in parts.ReadRelationships(workbookPart!).Values) {
            if (relationship.IsExternal || !relationship.Type.EndsWith("/slicerCache", StringComparison.Ordinal)) continue;
            using var part = new MemoryStream(parts.ReadPart(XlsbPackagePartReader.ResolveTarget(workbookPart!, relationship.Target)), writable: false);
            // A blank future-record header precedes the column id and the table id (MS-XLSB 2.4.282).
            while (XlsbRecordReader.TryRead(part, XlsbRecordReader.DefaultMaxRecordBytes, out XlsbRecord record)) {
                budget.Consume();
                if (record.Type == BrtBeginTableSlicerCache && XlsbFormulaTokenScanner.ReadUInt32(record.Data, 8) == table
                    && columns?.Contains(XlsbFormulaTokenScanner.ReadUInt32(record.Data, 4)) != false) return true;
            }
        }
        return false;
    }
}
