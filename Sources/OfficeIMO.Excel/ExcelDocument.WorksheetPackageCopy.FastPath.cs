using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private bool TryCopyWorksheetPartGraphToEmptyWorkbook(
            ExcelDocument sourceDocument,
            ExcelSheet sourceSheet,
            string validatedName,
            out WorksheetPackageCopyResult? result) {
            result = null;
            ExcelPartRef sourcePart = ExcelPartRef.Worksheet(sourceSheet);
            if (!CanAdoptSourceWorkbookIndexParts(sourceDocument)
                || CountWorkbookViews(sourceDocument) > CountWorkbookViews(this)
                || !CanCopyWorksheetPartGraphDirectly(sourceDocument, sourcePart)) {
                return false;
            }

            var cloner = new RelatedPartCloner();
            AdoptSourceWorkbookIndexParts(sourceDocument, cloner);
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef copiedPart = RelateOrCopy(workbook, sourcePart, cloner);
            IReadOnlyDictionary<string, string> tableNameMap = BuildIdentityTableNameMap(copiedPart);
            OfficeXmlNode sheet = AppendWorksheetElement(copiedPart, validatedName);
            CopyWorksheetVisibility(sourceSheet.SheetEntryMarkup, sheet);
            var targetSheet = new ExcelSheet(this, ExcelPartRef.Workbook(this), sheet);
            _tableNameCache = null;
            _nextTableId = null;
            MarkSheetCacheDirty();
            MarkPackageDirty();
            _requiresSavePreflight = false;
            workbook.SaveRoot();
            result = new WorksheetPackageCopyResult(targetSheet, tableNameMap);
            return true;
        }

        // The part is copied unread, so its sheet views must already match workbook views the target has.
        private static int CountWorkbookViews(ExcelDocument document) =>
            Math.Max(1, ExcelPartRef.Workbook(document).Root
                .Child(OfficeXmlNamespaces.SpreadsheetML, "bookViews")
                .Children(OfficeXmlNamespaces.SpreadsheetML, "workbookView").Count);

        private bool CanAdoptSourceWorkbookIndexParts(ExcelDocument sourceDocument) {
            ExcelPartRef sourceWorkbookPart = ExcelPartRef.Workbook(sourceDocument);
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            if (DateSystem != sourceDocument.DateSystem
                || ReadSheetElements().Any()
                || workbook.PartsOfKind(ExcelPartKind.Worksheet).Any()
                || workbook.WorkbookStyles.Exists
                || workbook.WorkbookSharedStrings.Exists
                || workbook.PartsOfKind(ExcelPartKind.Theme).Any()
                || sourceWorkbookPart.WorkbookStyles.IsRootLoaded
                || sourceWorkbookPart.WorkbookSharedStrings.IsRootLoaded
                || sourceWorkbookPart.PartsOfKind(ExcelPartKind.Theme).Any(static part => part.IsRootLoaded)) {
                return false;
            }

            // Owned edits can be pending even when there is no styles part or the SDK has not loaded its root.
            // Publish them before deciding whether the source's raw index parts can be carried over together.
            CommitPendingStylesheet();
            if (ExcelPartRef.Workbook(this).WorkbookStyles.Exists) {
                return false;
            }

            sourceDocument.CommitPendingStylesheet();
            return !ExcelPartRef.Workbook(sourceDocument).WorkbookStyles.IsRootLoaded;
        }

        private static bool CanCopyWorksheetPartGraphDirectly(ExcelDocument sourceDocument, ExcelPartRef sourcePart) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            ExcelPartRef sourceWorkbookPart = ExcelPartRef.Workbook(sourceDocument);
            OfficeXmlNode sourceWorkbook = sourceWorkbookPart.Root;
            if (sourcePart.IsRootLoaded
                || sourceWorkbookPart.WorkbookSharedStrings.Exists
                || sourceWorkbookPart.FirstPartOfKind(ExcelPartKind.CellMetadata).Exists
                || sourceWorkbook.Child(ns, "externalReferences").Exists
                || sourceWorkbook.Child(ns, "definedNames").Child(ns, "definedName").Exists
                || sourcePart.ExternalRelationships().Any()
                || sourcePart.Hyperlinks().Any()
                || sourcePart.Parts.Any(pair => pair.Part.Kind != ExcelPartKind.Table)
                || PartContainsFormulaOrCellMetadata(sourcePart)) {
                return false;
            }

            return sourcePart.PartsOfKind(ExcelPartKind.Table).All(tablePart =>
                !tablePart.IsRootLoaded
                && !tablePart.Parts.Any()
                && !tablePart.ExternalRelationships().Any()
                && !PartContainsFormulaOrCellMetadata(tablePart));
        }

        // A part of another package is copied with the parts it relates to; one of this package is related as it is.
        private static ExcelPartRef RelateOrCopy(ExcelPartRef owner, ExcelPartRef sourcePart, RelatedPartCloner cloner) =>
            owner.InSamePackageAs(sourcePart) ? owner.AddRelatedPart(sourcePart) : cloner.Clone(sourcePart, owner, relationshipId: null);

        private void AdoptSourceWorkbookIndexParts(ExcelDocument sourceDocument, RelatedPartCloner cloner) {
            ExcelPartRef sourceWorkbookPart = ExcelPartRef.Workbook(sourceDocument);
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            if (sourceWorkbookPart.WorkbookStyles is { Exists: true } sourceStylesPart) {
                RelateOrCopy(workbook, sourceStylesPart, cloner);
            }

            ExcelPartRef sourceThemePart = sourceWorkbookPart.FirstPartOfKind(ExcelPartKind.Theme);
            if (sourceThemePart.Exists) {
                RelateOrCopy(workbook, sourceThemePart, cloner);
            }
        }

        private static IReadOnlyDictionary<string, string> BuildIdentityTableNameMap(ExcelPartRef copiedPart) {
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (ExcelPartRef tablePart in copiedPart.PartsOfKind(ExcelPartKind.Table)) {
                OfficeXmlNode table = tablePart.Root;
                string? name = table.Attribute("name");
                string? displayName = table.Attribute("displayName");
                if (!string.IsNullOrWhiteSpace(name)) {
                    map[name!] = name!;
                }

                if (!string.IsNullOrWhiteSpace(displayName)) {
                    map[displayName!] = displayName!;
                }
            }

            return map;
        }

        private static bool PartContainsFormulaOrCellMetadata(ExcelPartRef part) {
            using Stream stream = part.OpenRead();
            using XmlReader reader = XmlReader.Create(stream, new XmlReaderSettings {
                DtdProcessing = DtdProcessing.Prohibit,
                IgnoreComments = true,
                IgnoreWhitespace = true,
                XmlResolver = null
            });
            while (reader.Read()) {
                if (reader.NodeType != XmlNodeType.Element) {
                    continue;
                }

                string localName = reader.LocalName;
                if (string.Equals(localName, "f", StringComparison.OrdinalIgnoreCase)
                    || localName.StartsWith("formula", StringComparison.OrdinalIgnoreCase)
                    || localName.StartsWith("queryTable", StringComparison.OrdinalIgnoreCase)) {
                    return true;
                }

                if (!reader.HasAttributes) {
                    continue;
                }

                bool isCell = string.Equals(localName, "c", StringComparison.OrdinalIgnoreCase);
                for (bool hasAttribute = reader.MoveToFirstAttribute(); hasAttribute; hasAttribute = reader.MoveToNextAttribute()) {
                    if ((isCell && (string.Equals(reader.LocalName, "cm", StringComparison.OrdinalIgnoreCase)
                            || string.Equals(reader.LocalName, "vm", StringComparison.OrdinalIgnoreCase)))
                        || string.Equals(reader.LocalName, "connectionId", StringComparison.OrdinalIgnoreCase)
                        || string.Equals(reader.LocalName, "queryTableFieldId", StringComparison.OrdinalIgnoreCase)) {
                        return true;
                    }
                }

                reader.MoveToElement();
            }

            return false;
        }
    }
}
