using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal static SheetViews CreateDefaultSheetViews() => new SheetViews(DefaultSheetViewsXml);

        private XDocument? ReadCommentVmlForRangeMutation() {
            ExcelPartRef part = TryGetCommentVmlPart();
            return part.Exists ? LoadOrCreateVmlDocument(part) : null;
        }

        private XDocument ReadStructuralVml(ExcelPartRef part) => LoadOrCreateVmlDocument(part);

        private void CommitWorkbookNoteDrawings() => CommitPendingCommentDrawings(ExcelPartRef.Workbook(_excelDocument));

        /// <summary>A sheet a new workbook added before its SDK opened is a new worksheet to the model, as one it adds is.</summary>
        internal void MarkAsNewWorksheet() {
            _hasWorksheetMutations = true;
            _requiresSavePreparation = true;
        }

        /// <summary>Reads relationship targets with the legacy writer's case-insensitive id matching and external-target requirement.</summary>
        internal IReadOnlyDictionary<string, Uri?> ReadLegacyExportHyperlinkTargets() =>
            WorksheetPart.HyperlinkRelationships
                .Where(relationship => !string.IsNullOrWhiteSpace(relationship.Id))
                .ToDictionary(relationship => relationship.Id!, relationship => relationship.IsExternal ? relationship.Uri : null,
                    StringComparer.OrdinalIgnoreCase);

        internal Sheet SheetElement => (Sheet)SheetEntryMarkup.SdkElement!;

        private WorksheetPart _worksheetPart => (WorksheetPart)WorksheetMetadataPart.SdkPart!;

        internal WorksheetPart DeferredMetadataWorksheetPart => _worksheetPart;

        internal WorksheetPart WorksheetPart => (WorksheetPart)GetWorksheetPartForExternalAccess().SdkPart!;

        private SpreadsheetDocument _spreadSheetDocument {
            get {
                _excelDocument.FlushPendingPackageEditsIfAny();
                return (SpreadsheetDocument)((WorkbookPart)WorkbookBinding.SdkPart!).OpenXmlPackage;
            }
        }

        internal ExcelSheet(ExcelDocument excelDocument, SpreadsheetDocument package, Sheet sheet)
            : this(excelDocument, package, sheet, registerSheetWrapper: true) { }

        internal ExcelSheet(ExcelDocument excelDocument, SpreadsheetDocument package, Sheet sheet, bool registerSheetWrapper)
            : this(excelDocument, ExcelPartRef.FromSdk(package), OfficeXmlNode.FromSdk(sheet), registerSheetWrapper) { }

        internal ExcelSheet(ExcelDocument excelDocument, WorkbookPart workbookpart, SpreadsheetDocument package, string name)
            : this(excelDocument, ExcelPartRef.FromSdk(workbookpart), name) { }

        /// <summary>Creates a worksheet comments part and installs its XML under the requested relationship id.</summary>
        internal void InstallLegacyComments(string id, OfficeXmlNode comments) {
            var part = WorksheetPart.AddNewPart<WorksheetCommentsPart>(id);
            using var markup = new MemoryStream(comments.OuterXml(), writable: false);
            part.FeedData(markup);
        }

        /// <summary>Installs the projected SpreadsheetML table under its source relationship id.</summary>
        internal void InstallProjectedTable(string id, OfficeXmlNode table) {
            ExcelPartRef.WorksheetForMetadata(this).AddNewPart(ExcelPartKind.Table, id).Feed(table.OuterXml());
        }

        internal void SaveWorksheetMarkupPreservingLineEndings(OfficeXmlNode worksheet) {
            WorksheetPart part = WorksheetPart;
            Utilities.ExcelXmlPartWriter.SavePreservingLineEndings(part.GetStream,
                writer => ExcelPartRef.WriteMarkup(worksheet, writer));
        }

        /// <summary>Attaches the SDK's sheet element and part to a sheet the load read without the SDK.</summary>
        internal void BindToSdk(SpreadsheetDocument document, Sheet sheet, WorksheetPart part) {
            ReplaceWorksheetPackageBinding(ExcelPartRef.FromSdk(document), OfficeXmlNode.FromSdk(sheet), ExcelPartRef.FromSdk(part));
            BindDeferredPageBreakHandles(ExcelPartRef.FromSdk(part));
            if (_worksheetPersistence != null) {
                // State gathered before binding belongs to the part from now on, as it would have from the start.
                WorksheetPersistenceStates.Remove(part);
                WorksheetPersistenceStates.Add(part, _worksheetPersistence);
                BindSparklineHandlesToSdk();
            }
        }
    }
}

namespace OfficeIMO.Excel.Utilities {
    internal static partial class ExcelWorksheetHyperlinkResolver {
        internal static ExcelHyperlinkInfo? CreateSnapshot(Hyperlink hyperlink, IReadOnlyDictionary<string, HyperlinkRelationship> targets) =>
            CreateSnapshot(OfficeXmlNode.FromSdk(hyperlink), id => targets.TryGetValue(id, out HyperlinkRelationship? target) ? target.Uri : null);
    }
}
