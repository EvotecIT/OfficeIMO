using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Writes the drawings, header pictures, notes, threaded comments and tables of a loaded worksheet that were added,
    /// edited or removed, with the record and the relationship that link each of them. Unchanged ones keep their source parts.
    /// </summary>
    internal sealed class XlsbWorksheetPartsRewrite {
        private readonly XlsbRewriteParts _package;
        private readonly ExcelDocument _document;
        private readonly ExcelSheet _sheet;
        private readonly XlsbSheet _source;
        private readonly XlsbWorkbook _workbook;
        private readonly XlsbFormulaWriteContext _formulas;
        private readonly XlsbRichTextFontTable? _fonts;
        private readonly XlsbPivotCacheTable _pivotCaches;
        private readonly string _workbookPart;
        private readonly HashSet<string> _usedIds;
        private readonly List<XlsbRecordBlockEdit> _edits = new List<XlsbRecordBlockEdit>();

        private XlsbWorksheetPartsRewrite(XlsbRewriteParts package, ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbWorkbook workbook,
            XlsbFormulaWriteContext formulas, XlsbRichTextFontTable? fonts, XlsbPivotCacheTable pivotCaches, string workbookPart, IEnumerable<string> usedIds) {
            _package = package;
            _document = document;
            _sheet = sheet;
            _source = source;
            _workbook = workbook;
            _formulas = formulas;
            _fonts = fonts;
            _pivotCaches = pivotCaches;
            _workbookPart = workbookPart;
            _usedIds = new HashSet<string>(usedIds, StringComparer.Ordinal);
        }

        /// <summary>Commits the changed parts to <paramref name="package"/> and returns the edits of the worksheet records that link them.</summary>
        internal static IReadOnlyList<XlsbRecordBlockEdit> Apply(XlsbRewriteParts package, ExcelDocument document, ExcelSheet sheet, XlsbSheet source,
            XlsbWorkbook workbook, XlsbFormulaWriteContext formulas, XlsbRichTextFontTable? fonts, XlsbPivotCacheTable pivotCaches, string workbookPart, IEnumerable<string> usedIds,
            IDictionary<string, byte[]> replacements, ISet<string> generatedTables) {
            var rewrite = new XlsbWorksheetPartsRewrite(package, document, sheet, source, workbook, formulas, fonts, pivotCaches, workbookPart, usedIds);
            rewrite.Apply();
            rewrite.ApplyTables(replacements, generatedTables);
            return rewrite._edits;
        }

        private void Apply() {
            XlsbProjectionPreservationGuard guard = _document.NativeXlsbPreservation;
            Replace(XlsbWriteLoss.Codes.Drawing, () => XlsbWorksheetDrawingWriter.IsUnchanged(_sheet, _source, _workbook, guard),
                new[] { _source.DrawingPartName == null ? null : _source.DrawingRelationshipId },
                XlsbWorksheetDrawingWriter.Append, XlsbWorksheetDrawingWriter.BrtDrawing);
            Replace(XlsbWriteLoss.Codes.Comment, KeepsCommentParts, new[] { _source.Comments?.RelationshipId, _source.Comments?.VmlRelationshipId },
                XlsbWorksheetCommentWriter.Append, XlsbWorksheetCommentWriter.BrtLegacyDrawing);
            Replace(XlsbWriteLoss.Codes.Drawing, () => XlsbWorksheetHeaderPictures.IsUnchanged(_sheet, _source, guard),
                new[] { _source.HeaderPicturesRelationshipId }, XlsbWorksheetHeaderPictures.Append, XlsbWorksheetHeaderPictures.BrtLegacyDrawingHF);
            Replace(XlsbWriteLoss.Codes.ThreadedComment,
                () => _package.Keeps(ExcelPartRef.Worksheet(_sheet).PartsOfKind(ExcelPartKind.ThreadedComments), _source.ThreadedCommentParts),
                _source.ThreadedCommentParts.Select(static part => part.Id), XlsbThreadedCommentParts.Append, recordType: null);
            Replace(XlsbWriteLoss.Codes.PivotTable, KeepsPivotTables, _source.PivotTables.Select(static table => table.RelationshipId), XlsbPivotCacheTable.Append, recordType: null);
        }

        private bool KeepsPivotTables() {
            if (XlsbPivotCacheTable.IsUnchanged(_sheet, _source, _package)) return true;
            XlsbPivotCacheTable.RequireRemovable(_sheet, _source, _package, _workbookPart);
            return false;
        }

        // XlsbWorksheetCommentRewrite edits the parts of a worksheet that had notes and still has some.
        private bool KeepsCommentParts() {
            bool notes = ExcelPartRef.Worksheet(_sheet).FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists;
            if (notes && _source.Comments == null && (_source.HasOtherLegacyDrawing || _source.LegacyDrawingRelationshipId != null)) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add notes to worksheet '{_sheet.Name}', whose legacy drawing holds other objects; save as .xlsx to keep the notes.");
            }
            return notes == (_source.Comments != null);
        }

        private void ApplyTables(IDictionary<string, byte[]> replacements, ISet<string> generatedTables) {
            XlsbWorksheetPackageParts? parts = null;
            string[] removed = Array.Empty<string>();
            IReadOnlyList<XlsbGeneratedRecord> list = Array.Empty<XlsbGeneratedRecord>();
            var tableParts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            var tablePartNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Table, _sheet, () => {
                var kept = XlsbWorksheetTableProjector.Pair(_sheet, _source);
                XlsbWorksheetTableWriter.Rewrite(new XlsbWorksheetFeatureContext(_document, _sheet, _formulas, parts: null), kept, tableParts, tablePartNames);
                int present = ExcelPartRef.Worksheet(_sheet).PartsOfKind(ExcelPartKind.Table).Count();
                bool projected = !_source.HasUnreadableTables;
                if (present == kept.Count && (kept.Count == _source.Tables.Count || !projected && present == 0)) return;
                if (!projected) {
                    throw new NotSupportedException($"Native XLSB rewriting cannot add or remove tables on worksheet '{_sheet.Name}', which holds a table that could not be read; save as .xlsx to retain that change.");
                }
                var keptIds = new HashSet<string>(kept.Select(static pair => pair.Source.RelationshipId), StringComparer.Ordinal);
                removed = _source.Tables.Keys.Where(id => !keptIds.Contains(id)).ToArray();
                foreach (string id in removed) XlsbWorksheetTableWriter.EnsureRemovable(_source.Tables[id], _document, _workbook, _formulas.Names, _sheet.Name);
                XlsbWorksheetPackageParts opened = _package.Open(_source.PartName!, _usedIds, removed);
                list = XlsbWorksheetTableWriter.Create(new XlsbWorksheetFeatureContext(_document, _sheet, _formulas, opened), keptIds);
                parts = opened;
            })) return;
            foreach (KeyValuePair<string, byte[]> table in tableParts) replacements[table.Key] = table.Value;
            generatedTables.UnionWith(tablePartNames);
            if (parts == null) return;
            generatedTables.UnionWith(parts.Parts.Select(static part => part.PartName));
            Commit(parts, removed);
            _edits.Add(new XlsbRecordBlockEdit(XlsbWorksheetTableWriter.BrtBeginListParts, XlsbWorksheetTableWriter.BrtEndListParts, list));
        }

        private void Commit(XlsbWorksheetPackageParts parts, string[] removed) {
            _package.Commit(parts, removed);
            _usedIds.ExceptWith(removed);
            foreach (var relationship in parts.Relationships) _usedIds.Add(relationship.Id);
        }

        private void Replace(string code, Func<bool> unchanged, IEnumerable<string?> sourceIds,
            Action<XlsbWorksheetFeatureRecords, XlsbWorksheetFeatureContext> append, int? recordType) {
            XlsbWorksheetPackageParts? parts = null;
            string[] removed = Array.Empty<string>();
            var records = new XlsbWorksheetFeatureRecords();
            if (!XlsbWriteLoss.TryWrite(code, _sheet, () => {
                if (unchanged()) return;
                removed = sourceIds.OfType<string>().ToArray();
                XlsbWorksheetPackageParts opened = _package.Open(_source.PartName!, _usedIds, removed);
                append(records, new XlsbWorksheetFeatureContext(_document, _sheet, _formulas, opened, _fonts) { PivotCaches = _pivotCaches });
                parts = opened;
            }) || parts == null) return;
            Commit(parts, removed);
            if (recordType is int type) _edits.Add(new XlsbRecordBlockEdit(type, type, records.Drawings));
        }
    }
}
