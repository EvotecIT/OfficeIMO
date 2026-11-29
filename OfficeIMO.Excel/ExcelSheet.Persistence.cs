using OfficeIMO.Excel.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using System.Runtime.CompilerServices;
using System.Xml.Linq;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        // Sheet wrappers can be recreated when caching is disabled or a sheet is added.
        // Pending serialization belongs to the package part and must outlive any one wrapper.
        private static readonly ConditionalWeakTable<WorksheetPart, WorksheetPersistenceState> WorksheetPersistenceStates = new();
        private static readonly ConditionalWeakTable<WorksheetPart, WorksheetGridAttachment> WorksheetGridAttachments = new();
        private WorksheetPersistenceState? _worksheetPersistence;
        private WorksheetGridAttachment? _worksheetGridAttachment;
        private WorksheetGridAttachment GridAttachment => _worksheetGridAttachment ??=
            WorksheetGridAttachments.GetValue(BoundWorksheetPart, static _ => new WorksheetGridAttachment());
        private WorksheetPersistenceState Persistence => _worksheetPersistence ??= _worksheetPartValue == null && _deferredEntry != null
            // A sheet whose package the SDK has not opened keeps its state here until it binds to its part.
            ? new WorksheetPersistenceState()
            : WorksheetPersistenceStates.GetValue(_worksheetPart, static _ => new WorksheetPersistenceState());
        private HashSet<ExcelPartRef> PendingPartSaves => Persistence.PartSaves;
        private Dictionary<VmlDrawingPart, XDocument> PendingCommentVmlDocuments => Persistence.CommentVmlDocuments;
        private bool _requiresSavePreparation {
            get => Persistence.RequiresSavePreparation;
            set => Persistence.RequiresSavePreparation = value;
        }

        private sealed class WorksheetPersistenceState {
            internal readonly WorksheetReadCache ReadCaches = new();
            internal readonly HashSet<ExcelPartRef> PartSaves = new();
            internal readonly Dictionary<VmlDrawingPart, XDocument> CommentVmlDocuments = new();
            internal CommentVmlShapeIndex? CommentVmlShapes;
            internal bool RequiresSavePreparation;
            /// <summary>Print settings on this sheet were chosen by the table defaults, not by the caller.</summary>
            internal bool OwnsTablePrintDefaults;
            internal MergeReferenceIndex? MergeReferences;
            internal TableHeaderIndex? TableHeaders;
            /// <summary>The rId number after the last one a new table took, tried before scanning every relationship.</summary>
            internal int NextTableRelationshipNumber;
        }

        private sealed class WorksheetGridAttachment {
            internal ExcelWorksheetGrid? Grid;
        }

        /// <summary>
        /// Persists pending changes on this worksheet to its underlying OpenXml part.
        /// </summary>
        internal void Commit() {
            CommitPendingPartChanges();
            SaveWorksheetMetadata();
            _requiresSavePreparation = false;
        }

        internal void CommitPendingParts() => CommitPendingPartChanges();

        internal static bool TryGetLoadedGrid(WorksheetPart part, out ExcelWorksheetGrid grid) {
            grid = null!;
            if (!WorksheetGridAttachments.TryGetValue(part, out WorksheetGridAttachment? attachment)
                || attachment.Grid == null) return false;
            grid = attachment.Grid;
            return true;
        }

        internal static void WriteWorksheet(ExcelWorksheetGrid grid, System.IO.Stream destination, bool standalone = false) {
            Worksheet worksheet = (Worksheet)grid.Metadata.SdkElement!;
            var metadata = new ExcelPartBuffer();
            try {
                if (ExcelWorksheetMetadataScan.HasCarriageReturnText(worksheet)) {
                    Utilities.ExcelXmlPartWriter.WritePreservingLineEndings(metadata, worksheet.WriteTo);
                } else if (standalone) {
                    Utilities.ExcelXmlPartWriter.WritePreservingLineEndings(metadata, worksheet.WriteTo, standalone: true);
                } else {
                    worksheet.Save(metadata);
                }
                ExcelWorksheetGridSerializer.Write(destination, grid, metadata.Buffer, metadata.ContentLength);
            } finally {
                metadata.Release();
            }
        }

        internal void SaveWorksheetMetadata() {
            WorksheetRoot.Save();
        }

        private void CommitPendingPartChanges() {
            if (PendingPartSaves.Count != 0) {
                // A cleared comment or removed table can detach a queued part before Save.
                var attached = new HashSet<ExcelPartRef>();
                foreach ((_, ExcelPartRef part) in ExcelPartRef.WorksheetForMetadata(this).Parts) attached.Add(part);
                foreach (ExcelPartRef part in PendingPartSaves) {
                    if (attached.Contains(part)) part.SaveRoot();
                }
            }
            PendingPartSaves.Clear();
            CommitCommentVmlChanges();
        }

        /// <summary>Flushes deferred payloads before a transaction captures the package streams for rollback.</summary>
        private void FlushPendingPartsBeforeMutationSnapshot() {
            _excelDocument.CommitPendingStylesheet();
            foreach (ExcelSheet sheet in _excelDocument.GetSheetsForLockedOperation()) sheet.CommitPendingPartChanges();
        }

        private void ResetPendingPartsAfterMutationRollback() {
            foreach (WorksheetPart part in _excelDocument.WorkbookPartRoot.WorksheetParts) {
                if (!WorksheetPersistenceStates.TryGetValue(part, out WorksheetPersistenceState? state)) continue;
                state.PartSaves.Clear();
                state.CommentVmlDocuments.Clear();
                state.CommentVmlShapes = null;
                state.MergeReferences = null;
                state.TableHeaders = null;
                state.NextTableRelationshipNumber = 0;
            }
        }

        // Note drawings stay loaded until the save writes them, whatever cleared the preparation flag since.
        internal bool RequiresSavePreparation => _requiresSavePreparation || PendingCommentVmlDocuments.Count > 0;

        // A direct-save model kept beside materialized rows must see every edit, or the save writes it instead.
        private bool CanSkipSavePreparationMark
            => _requiresSavePreparation && _excelDocument.IsPackageDirty && !_excelDocument.HasMaterializedDirectDataSetFastSaveModel;

        internal void MarkRequiresSavePreparation() {
            _excelDocument.InvalidateWorksheetMetadataSnapshots();
            if (CanSkipSavePreparationMark) {
                return;
            }

            _requiresSavePreparation = true;
            _excelDocument.MarkRequiresSavePreflight();
        }

        internal void MarkRequiresWorksheetPreparation() {
            _excelDocument.InvalidateWorksheetMetadataSnapshots();
            if (CanSkipSavePreparationMark) {
                return;
            }

            _requiresSavePreparation = true;
            _excelDocument.MarkPackageDirty();
        }

        /// <summary>Queues a worksheet-owned XML part for the next workbook save.</summary>
        internal void DeferPartSave(OpenXmlPart part) => DeferPartSave(ExcelPartRef.FromSdk(part));

        internal void DeferPartSave(ExcelPartRef part) {
            PendingPartSaves.Add(part);
            MarkRequiresSavePreparation();
        }
    }
}
