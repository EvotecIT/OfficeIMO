using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private const int WorkbookDateNamespace = OfficeXmlNamespaces.SpreadsheetML;

        /// <summary>
        /// Gets or sets the workbook date system used for serialized date values.
        /// </summary>
        public ExcelDateSystem DateSystem {
            get {
                if (_deferredWorkbook is { } deferred) return DateSystemOf(deferred.Date1904);
                OfficeXmlNode workbook = ExcelPartRef.Workbook(this).Root;
                if (_readDateSystem is { } known && known.Workbook.Equals(workbook) && known.Version == workbook.Tree?.Version) return known.Value;
                int version = workbook.Tree?.Version ?? 0;
                ExcelDateSystem value = DateSystemOf(workbook.Child(WorkbookDateNamespace, "workbookPr").BooleanAttribute("date1904") == true);
                if (workbook.Exists) _readDateSystem = new ReadDateSystem(workbook, version, value);
                return value;
            }
            set {
                if (value is not (ExcelDateSystem.NineteenHundred or ExcelDateSystem.NineteenFour)) {
                    throw new ArgumentOutOfRangeException(nameof(value), value, "Unsupported Excel date system.");
                }

                Locking.ExecuteWrite(EnsureLock(), () => {
                    if (DateSystem == value) return;
                    // A package edit that declines (recorded cells it cannot write, for one) leaves the change to the workbook model.
                    if (!(SourceFormat == ExcelFileFormat.Xlsx && _deferredWorkbook != null && !RequiresDeferredMaterialization
                        && SetOwnedDateSystem(value))) {
                        SetDateSystemInOpenWorkbook(value);
                    }
                });
            }
        }

        // The date system as of one version of the workbook markup; every date cell asks for it.
        private ReadDateSystem? _readDateSystem;

        private sealed class ReadDateSystem(OfficeXmlNode workbook, int version, ExcelDateSystem value) {
            internal OfficeXmlNode Workbook { get; } = workbook;
            internal int Version { get; } = version;
            internal ExcelDateSystem Value { get; } = value;
        }

        private static ExcelDateSystem DateSystemOf(bool use1904) =>
            use1904 ? ExcelDateSystem.NineteenFour : ExcelDateSystem.NineteenHundred;

        private bool SetOwnedDateSystem(ExcelDateSystem target) {
            return WithDeferredOpenGate(() => {
                ExcelDeferredWorkbook workbook = _deferredWorkbook!;
                var records = TakeDeferredEdits();
                bool completed = false;
                try {
                    completed = TryEditOwnedPackage((package, workbookPartName) => {
                        foreach ((ExcelSheet sheet, _) in records)
                            NormalizeOwnedImplicitRows(ReadPartRoot(package, sheet.DeferredEntry!.PartName));
                        _deferredSaveDeclineReason = null;
                        if (records.Length != 0 && !TryApplyOwnedCellEdits(package, workbook, CopyTabularEdits(records), out _)) return false;

                        StylesCache styles = ReadDateSystemStyles(package, workbookPartName);
                        if (styles.HasDateStyles) {
                            foreach (ExcelDeferredSheet sheet in workbook.Sheets) {
                                if (sheet.IsWorksheet) ShiftDateSerials(ReadPartRoot(package, sheet.PartName), styles, target);
                            }
                        }
                        WriteDateSystem(ReadPartRoot(package, workbookPartName), target);
                        return true;
                    });
                    if (completed) {
                        workbook.Date1904 = target == ExcelDateSystem.NineteenFour;
                        RefreshDeferredDirectDataSetDateSystem(target);
                        foreach ((ExcelSheet sheet, _) in records) sheet.DeferredEntry!.IsNewSheet = false;
                    }
                } finally {
                    if (!completed) RestoreDeferredEdits(records);
                }
                return completed;
            });
        }

        private static StylesCache ReadDateSystemStyles(OfficeOpcEditablePackage package, string workbookPartName) {
            string? partName = package.GetRelatedPartName(workbookPartName, StylesRelationshipType);
            if (partName == null || !package.PartExists(partName)) return StylesCache.Empty();
            using OfficePooledBytes bytes = package.ReadPart(partName, serializeParsedXml: true);
            using var stream = new MemoryStream(bytes.Array, 0, bytes.Length, writable: false);
            return StylesCache.Build(stream);
        }

        private static void NormalizeOwnedImplicitRows(OfficeXmlNode worksheet) {
            const int ns = OfficeXmlNamespaces.SpreadsheetML;
            uint previous = 0;
            foreach (OfficeXmlNode row in worksheet.Child(ns, "sheetData").Children(ns, "row")) {
                if (row.Attribute("r") != null) {
                    if (row.UInt32Attribute("r") is uint explicitIndex) previous = explicitIndex;
                    continue;
                }

                uint inferred = checked(previous + 1U);
                foreach (OfficeXmlNode cell in row.Children(ns, "c")) {
                    if (cell.Attribute("r") is string reference
                        && ExcelA1.TryParseCellReferenceFast(reference, out int index, out _) && index > 0) {
                        inferred = (uint)index;
                        break;
                    }
                }
                row.SetUInt32Attribute("r", inferred);
                previous = inferred;
            }
        }

        private void SetDateSystemInOpenWorkbook(ExcelDateSystem target) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            StylesCache styles = StylesCache.Build(workbook);
            if (styles.HasDateStyles) {
                long offset = DateSystemOffset(target);
                foreach (ExcelSheet sheet in GetSheetsForLockedOperation()) {
                    ExcelWorksheetGrid grid = sheet.GetWorksheetGridIncludingPendingCells();
                    foreach (ExcelGridRow row in grid.Rows) {
                        for (int position = 0; position < row.CompactCount; position++) {
                            ref ExcelStoredCell cell = ref row.CompactCellAt(position);
                            if (cell.Type is ExcelStoredCellType.Absent or ExcelStoredCellType.Number
                                && cell.HasStyle && styles.IsDateLike(cell.Style)
                                && ShiftSerialText(cell.Value, offset) is string shifted) {
                                cell = new ExcelStoredCell(cell.Column, cell.Style, cell.HasStyle, cell.Type, shifted);
                            }
                        }
                        foreach (ExcelGridCell cell in row.MarkupCells) {
                            if (cell.Markup.Attribute("t") is not (null or "n") || cell.CellFormula != null
                                || cell.StyleIndex is not uint index || !styles.IsDateLike(index)) continue;
                            if (ShiftSerialText(cell.ValueText, offset) is string shifted) cell.ValueText = shifted;
                        }
                    }
                }
            }

            WriteDateSystem(workbook.Root, target);
            RefreshDeferredDirectDataSetDateSystem(target);
            workbook.SaveRoot();
            MarkPackageDirty();
        }

        private static void WriteDateSystem(OfficeXmlNode workbook, ExcelDateSystem target) {
            OfficeXmlNode properties = workbook.Child(WorkbookDateNamespace, "workbookPr");
            if (properties.IsNone) {
                properties = workbook.CreateElement(WorkbookDateNamespace, "workbookPr");
                OpenXmlWorkbookElementOrder.InsertInOrder(workbook, properties);
            }
            properties.SetBooleanAttribute("date1904", target == ExcelDateSystem.NineteenFour ? true : null);
        }

        private static bool ShiftDateSerials(OfficeXmlNode worksheet, StylesCache styles, ExcelDateSystem target) {
            long offset = DateSystemOffset(target);
            bool changed = false;
            foreach (OfficeXmlNode data in worksheet.Children(WorkbookDateNamespace, "sheetData")) {
                foreach (OfficeXmlNode row in data.Children(WorkbookDateNamespace, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(WorkbookDateNamespace, "c")) {
                        if (cell.Attribute("t") is not (null or "n") || cell.Child(WorkbookDateNamespace, "f").Exists
                            || cell.UInt32Attribute("s") is not uint index || !styles.IsDateLike(index)) continue;

                        OfficeXmlNode value = cell.Child(WorkbookDateNamespace, "v");
                        if (value.Exists && ShiftSerialText(value.InnerText, offset) is string shifted) {
                            value.SetInnerText(shifted);
                            changed = true;
                        }
                    }
                }
            }
            return changed;
        }

        private static long DateSystemOffset(ExcelDateSystem target) => target == ExcelDateSystem.NineteenFour
            ? -(long)ExcelDateSystemConverter.Date1904OffsetDays : (long)ExcelDateSystemConverter.Date1904OffsetDays;

        private static string? ShiftSerialText(string? text, long offset) =>
            text != null && OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double serial)
                ? InvariantNumberText.Get(ExcelDateSystemConverter.ShiftSerialDays(serial, offset)) : null;
    }
}
