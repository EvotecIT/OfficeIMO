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
                OfficeXmlNode properties = ExcelPartRef.Workbook(this).Root.Child(WorkbookDateNamespace, "workbookPr");
                return DateSystemOf(properties.BooleanAttribute("date1904") == true);
            }
            set {
                if (value is not (ExcelDateSystem.NineteenHundred or ExcelDateSystem.NineteenFour)) {
                    throw new ArgumentOutOfRangeException(nameof(value), value, "Unsupported Excel date system.");
                }

                Locking.ExecuteWrite(EnsureLock(), () => {
                    if (DateSystem == value) return;
                    if (SourceFormat == ExcelFileFormat.Xlsx && _deferredWorkbook != null && !RequiresDeferredMaterialization) {
                        SetOwnedDateSystem(value);
                    } else {
                        SetDateSystemInOpenWorkbook(value);
                    }
                });
            }
        }

        private static ExcelDateSystem DateSystemOf(bool use1904) =>
            use1904 ? ExcelDateSystem.NineteenFour : ExcelDateSystem.NineteenHundred;

        private void SetOwnedDateSystem(ExcelDateSystem target) {
            WithDeferredOpenGate(() => {
                ExcelDeferredWorkbook workbook = _deferredWorkbook!;
                var records = TakeDeferredEdits();
                bool completed = false;
                try {
                    completed = TryEditOwnedPackage((package, workbookPartName) => {
                        _deferredSaveDeclineReason = null;
                        if (records.Length != 0 && !TryApplyOwnedCellEdits(package, workbook, CopyTabularEdits(records), out _)) {
                            throw new InvalidDataException(_deferredSaveDeclineReason ?? "Unable to update the workbook's recorded cells.");
                        }

                        string? stylePart = package.GetRelatedPartName(workbookPartName, StylesRelationshipType);
                        if (stylePart != null && package.PartExists(stylePart)) {
                            StylesCache styles = StylesCache.Build(ReadPartRoot(package, stylePart));
                            if (styles.HasDateStyles) {
                                foreach (ExcelDeferredSheet sheet in workbook.Sheets) {
                                    if (sheet.IsWorksheet) ShiftDateSerials(ReadPartRoot(package, sheet.PartName), styles, target);
                                }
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

        private void SetDateSystemInOpenWorkbook(ExcelDateSystem target) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            StylesCache styles = StylesCache.Build(workbook);
            if (styles.HasDateStyles) {
                foreach (ExcelPartRef worksheet in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                    if (ShiftDateSerials(worksheet.Root, styles, target)) worksheet.SaveRoot();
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
            long offset = target == ExcelDateSystem.NineteenFour
                ? -(long)ExcelDateSystemConverter.Date1904OffsetDays : (long)ExcelDateSystemConverter.Date1904OffsetDays;
            bool changed = false;
            foreach (OfficeXmlNode data in worksheet.Children(WorkbookDateNamespace, "sheetData")) {
                foreach (OfficeXmlNode row in data.Children(WorkbookDateNamespace, "row")) {
                    foreach (OfficeXmlNode cell in row.Children(WorkbookDateNamespace, "c")) {
                        if (cell.Attribute("t") is not (null or "n") || cell.Child(WorkbookDateNamespace, "f").Exists
                            || cell.UInt32Attribute("s") is not uint index || !styles.IsDateLike(index)) continue;

                        OfficeXmlNode value = cell.Child(WorkbookDateNamespace, "v");
                        if (value.Exists && OfficeRoundTripText.TryParse(value.InnerText, NumberStyles.Float,
                            CultureInfo.InvariantCulture, out double serial)) {
                            value.SetInnerText(InvariantNumberText.Get(ExcelDateSystemConverter.ShiftSerialDays(serial, offset)));
                            changed = true;
                        }
                    }
                }
            }
            return changed;
        }
    }
}
