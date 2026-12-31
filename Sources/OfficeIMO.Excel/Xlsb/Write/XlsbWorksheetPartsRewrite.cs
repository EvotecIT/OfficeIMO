using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Package;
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
        private readonly XlsbFilterControlTable _filterControls;
        private readonly string _workbookPart;
        private readonly HashSet<string> _usedIds;
        private readonly List<XlsbRecordBlockEdit> _edits = new List<XlsbRecordBlockEdit>();

        private XlsbWorksheetPartsRewrite(XlsbRewriteParts package, ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbWorkbook workbook,
            XlsbFormulaWriteContext formulas, XlsbRichTextFontTable? fonts, XlsbPivotCacheTable pivotCaches, XlsbFilterControlTable filterControls, string workbookPart, IEnumerable<string> usedIds) {
            _package = package;
            _document = document;
            _sheet = sheet;
            _source = source;
            _workbook = workbook;
            _formulas = formulas;
            _fonts = fonts;
            _pivotCaches = pivotCaches;
            _filterControls = filterControls;
            _workbookPart = workbookPart;
            _usedIds = new HashSet<string>(usedIds, StringComparer.Ordinal);
        }

        /// <summary>Commits the changed parts to <paramref name="package"/> and returns the edits of the worksheet records that link them.</summary>
        internal static IReadOnlyList<XlsbRecordBlockEdit> Apply(XlsbRewriteParts package, ExcelDocument document, ExcelSheet sheet, XlsbSheet source,
            XlsbWorkbook workbook, XlsbFormulaWriteContext formulas, XlsbRichTextFontTable? fonts, XlsbPivotCacheTable pivotCaches, XlsbFilterControlTable filterControls, string workbookPart, IEnumerable<string> usedIds, string? printerSettingsId,
            IDictionary<string, byte[]> replacements, ISet<string> generatedTables) {
            var rewrite = new XlsbWorksheetPartsRewrite(package, document, sheet, source, workbook, formulas, fonts, pivotCaches, filterControls, workbookPart, usedIds);
            rewrite.Apply(replacements);
            rewrite.ApplyPrinterSettings(printerSettingsId);
            rewrite.ApplyTables(replacements, generatedTables);
            rewrite.ApplyFilterControls();
            return rewrite._edits;
        }

        private void Apply(IDictionary<string, byte[]> replacements) {
            XlsbProjectionPreservationGuard guard = _document.NativeXlsbPreservation;
            Replace(XlsbWriteLoss.Codes.Drawing, () => XlsbWorksheetDrawingWriter.IsUnchanged(_sheet, _source, _workbook, guard, _filterControls),
                new[] { _source.DrawingPartName == null ? null : _source.DrawingRelationshipId },
                XlsbWorksheetDrawingWriter.Append, XlsbWorksheetDrawingWriter.BrtDrawing);
            if (!ApplyNotesBesideObjects(replacements)) {
                Replace(XlsbWriteLoss.Codes.Comment, KeepsCommentParts, new[] { _source.Comments?.RelationshipId, _source.Comments?.VmlRelationshipId },
                    XlsbWorksheetCommentWriter.Append, XlsbWorksheetCommentWriter.BrtLegacyDrawing);
            }
            Replace(XlsbWriteLoss.Codes.Drawing, () => XlsbWorksheetHeaderPictures.IsUnchanged(_sheet, _source, guard),
                new[] { _source.HeaderPicturesRelationshipId }, XlsbWorksheetHeaderPictures.Append, XlsbWorksheetHeaderPictures.BrtLegacyDrawingHF);
            Replace(XlsbWriteLoss.Codes.ThreadedComment,
                () => _package.Keeps(ExcelPartRef.Worksheet(_sheet).PartsOfKind(ExcelPartKind.ThreadedComments), _source.ThreadedCommentParts),
                _source.ThreadedCommentParts.Select(static part => part.Id), XlsbThreadedCommentParts.Append, recordType: null);
            Replace(XlsbWriteLoss.Codes.PivotTable, KeepsPivotTables, _source.PivotTables.Select(static table => table.RelationshipId), XlsbPivotCacheTable.Append, recordType: null);
        }

        private void ApplyPrinterSettings(string? id) {
            string? sourceId = _source.PageSetup?.PrinterSettingsRelationshipId;
            ExcelPartRef settings = id == null ? default : ExcelPartRef.WorksheetForMetadata(_sheet).GetPartById(id);
            // The page setup that stays keeps its settings.
            if (id == sourceId && (settings.IsNone || _document.NativeXlsbPreservation.MatchesCapturedGraph(settings))) return;
            string[] removed = sourceId == null ? Array.Empty<string>() : new[] { sourceId };
            XlsbWorksheetPackageParts parts = _package.Open(_source.PartName!, _usedIds, removed);
            if (id != null) XlsbWorksheetPrinterSettings.Append(parts, settings, id);
            Commit(parts, removed);
        }

        private bool KeepsPivotTables() {
            if (XlsbPivotCacheTable.IsUnchanged(_sheet, _source, _package)) return true;
            XlsbPivotCacheTable.RequireRemovable(_sheet, _source, _package, _workbookPart);
            return false;
        }

        private bool HasNotes => ExcelPartRef.Worksheet(_sheet).FirstPartOfKind(ExcelPartKind.WorksheetComments).Exists;

        // XlsbWorksheetCommentRewrite edits the parts of a worksheet that had notes and still has some.
        private bool KeepsCommentParts() => HasNotes == (_source.Comments != null);

        /// <summary>
        /// Adds the first notes to a worksheet, or removes the last ones, when objects such as form controls share the drawing
        /// with them. The drawing keeps its record, name and relationships. Returns false when no other objects are involved.
        /// </summary>
        private bool ApplyNotesBesideObjects(IDictionary<string, byte[]> replacements) {
            bool adds = HasNotes && _source.Comments == null && _source.HasOtherLegacyDrawing;
            bool removes = !HasNotes && _source.Comments?.VmlPartName != null
                && _sheet.WorksheetMetadataRoot.Child(Core.Internal.OpenXml.OfficeXmlNamespaces.SpreadsheetML, "legacyDrawing").Exists;
            if (!adds && !removes) return false;
            string[] removed = removes ? new[] { _source.Comments!.RelationshipId } : Array.Empty<string>();
            XlsbWorksheetPackageParts? parts = null;
            string drawingName = string.Empty;
            byte[] drawing = Array.Empty<byte>();
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Comment, _sheet, () => {
                XlsbWorksheetPackageParts opened = _package.Open(_source.PartName!, _usedIds, removed);
                if (removes) {
                    drawingName = _source.Comments!.VmlPartName!;
                    drawing = XlsbWorksheetCommentModel.ReadDrawing(_sheet);
                } else {
                    if (_source.OtherLegacyDrawingId == null || _package.ReadSource(drawingName = XlsbPackagePartReader.ResolveTarget(_source.PartName!,
                        _source.Relationships[_source.OtherLegacyDrawingId].Target)) is not { } loaded) {
                        throw new NotSupportedException($"Native XLSB rewriting cannot add notes to worksheet '{_sheet.Name}', because its drawing with other objects can't be found; save as .xlsx to keep the notes.");
                    }
                    drawing = XlsbWorksheetCommentWriter.AppendComments(opened, new XlsbWorksheetFeatureContext(_document, _sheet, _formulas, opened, _fonts), loaded);
                }
                parts = opened;
            }) || parts == null) return true;
            Commit(parts, removed);
            replacements[drawingName] = drawing;
            return true;
        }

        /// <summary>Why the tables of a worksheet can't be written as they are now, or null when they can. A new worksheet has no <paramref name="source"/>.</summary>
        internal static string? FindTableRefusal(ExcelDocument document, ExcelSheet sheet, XlsbSheet? source, XlsbWorkbook workbook, XlsbFormulaWriteContext formulas) {
            var context = new XlsbWorksheetFeatureContext(document, sheet, formulas,
                new XlsbWorksheetPackageParts("xl/worksheets/sheet1.bin", new XlsbPartNameAllocator(), Array.Empty<string>()));
            try {
                HashSet<string>? keptIds = null;
                if (source != null) {
                    XlsbWorksheetTableWriter.Rewrite(context, XlsbWorksheetTableProjector.Pair(sheet, source), workbook, formulas, new Dictionary<string, byte[]>(), new HashSet<string>());
                    if (!ChangesTableList(document, sheet, source, workbook, formulas, out keptIds, out _)) return null;
                }
                XlsbWorksheetTableWriter.Create(context, keptIds);
                return null;
            } catch (NotSupportedException exception) {
                return exception.Message;
            }
        }

        // Whether tables were added or removed, after checking that they can be.
        private static bool ChangesTableList(ExcelDocument document, ExcelSheet sheet, XlsbSheet source, XlsbWorkbook workbook, XlsbFormulaWriteContext formulas,
            out HashSet<string> keptIds, out string[] removed) {
            var kept = new HashSet<string>(XlsbWorksheetTableProjector.Pair(sheet, source).Select(static pair => pair.Source.RelationshipId), StringComparer.Ordinal);
            keptIds = kept;
            removed = Array.Empty<string>();
            int present = ExcelPartRef.Worksheet(sheet).PartsOfKind(ExcelPartKind.Table).Count();
            bool projected = !source.HasUnreadableTables;
            if (present == kept.Count && (kept.Count == source.Tables.Count || !projected && present == 0)) return false;
            if (!projected) {
                throw new NotSupportedException($"Native XLSB rewriting cannot add or remove tables on worksheet '{sheet.Name}', which holds a table that could not be read; save as .xlsx to retain that change.");
            }
            removed = source.Tables.Keys.Where(id => !kept.Contains(id)).ToArray();
            foreach (string id in removed) XlsbWorksheetTableWriter.EnsureRemovable(source.Tables[id], document, workbook, formulas, sheet.Name);
            return true;
        }

        private void ApplyTables(IDictionary<string, byte[]> replacements, ISet<string> generatedTables) {
            XlsbWorksheetPackageParts? parts = null;
            string[] removed = Array.Empty<string>();
            IReadOnlyList<XlsbGeneratedRecord> list = Array.Empty<XlsbGeneratedRecord>();
            var tableParts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            var tablePartNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (!XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.Table, _sheet, () => {
                _formulas.Kept.EnsureReplaced(_sheet, XlsbWriteLoss.Codes.Table);
                XlsbWorksheetTableWriter.Rewrite(new XlsbWorksheetFeatureContext(_document, _sheet, _formulas, parts: null),
                    XlsbWorksheetTableProjector.Pair(_sheet, _source), _workbook, _formulas, tableParts, tablePartNames);
                if (!ChangesTableList(_document, _sheet, _source, _workbook, _formulas, out HashSet<string> keptIds, out removed)) return;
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

        private void ApplyFilterControls() {
            if (!_filterControls.Changes(_sheet, _source)) return;
            string[] removed = _source.FilterControls.Select(static control => control.RelationshipId).ToArray();
            XlsbWorksheetPackageParts parts = _package.Open(_source.PartName!, _usedIds, removed);
            _edits.AddRange(_filterControls.Rewrite(_sheet, _source, parts));
            Commit(parts, removed);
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
                append(records, new XlsbWorksheetFeatureContext(_document, _sheet, _formulas, opened, _fonts) { PivotCaches = _pivotCaches, FilterControls = _filterControls });
                parts = opened;
            }) || parts == null) return;
            Commit(parts, removed);
            if (recordType is int type) _edits.Add(new XlsbRecordBlockEdit(type, type, records.Drawings));
        }
    }
}
