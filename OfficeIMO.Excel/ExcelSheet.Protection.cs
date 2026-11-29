using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets whether the worksheet is protected.
        /// </summary>
        public bool IsProtected => WorksheetGridRoot.Child(OfficeXmlNamespaces.SpreadsheetML, "sheetProtection").Exists;

        /// <summary>
        /// Applies worksheet protection using the provided options.
        /// </summary>
        /// <param name="options">Protection options (defaults allow selection of locked/unlocked cells).</param>
        public void Protect(ExcelSheetProtectionOptions? options = null) {
            var opts = options ?? new ExcelSheetProtectionOptions();

            WriteLock(() => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode worksheet = WorksheetGridRoot;
                OfficeXmlNode protection = worksheet.Child(spreadsheet, "sheetProtection");
                if (protection.IsNone) {
                    protection = worksheet.InsertBefore(worksheet.CreateElement(spreadsheet, "sheetProtection"),
                        worksheet.Child(spreadsheet, "extLst"));
                }

                protection.SetBooleanAttribute("sheet", true);
                protection.SetBooleanAttribute("selectLockedCells", !opts.AllowSelectLockedCells);
                protection.SetBooleanAttribute("selectUnlockedCells", !opts.AllowSelectUnlockedCells);
                protection.SetBooleanAttribute("formatCells", !opts.AllowFormatCells);
                protection.SetBooleanAttribute("formatColumns", !opts.AllowFormatColumns);
                protection.SetBooleanAttribute("formatRows", !opts.AllowFormatRows);
                protection.SetBooleanAttribute("insertColumns", !opts.AllowInsertColumns);
                protection.SetBooleanAttribute("insertRows", !opts.AllowInsertRows);
                protection.SetBooleanAttribute("insertHyperlinks", !opts.AllowInsertHyperlinks);
                protection.SetBooleanAttribute("deleteColumns", !opts.AllowDeleteColumns);
                protection.SetBooleanAttribute("deleteRows", !opts.AllowDeleteRows);
                protection.SetBooleanAttribute("sort", !opts.AllowSort);
                protection.SetBooleanAttribute("autoFilter", !opts.AllowAutoFilter);
                protection.SetBooleanAttribute("pivotTables", !opts.AllowPivotTables);
                protection.SetBooleanAttribute("objects", opts.ProtectObjects);
                protection.SetBooleanAttribute("scenarios", opts.ProtectScenarios);
                string? hash = ExcelProtectionHash.ResolveLegacyHash(opts.Password, opts.LegacyPasswordHash);
                if (hash != null) {
                    protection.SetAttribute("password", hash);
                } else {
                    protection.SetAttribute("password", null);
                }

                EnsureWorksheetElementOrder(save: false);
            });
        }

        /// <summary>
        /// Applies worksheet protection with permissions for common Excel table editing workflows.
        /// </summary>
        public void ProtectTableEditing(string? password = null) {
            Protect(ExcelSheetProtectionOptions.TableEditing(password));
        }

        /// <summary>
        /// Removes worksheet protection.
        /// </summary>
        public void Unprotect() {
            WriteLock(() => {
                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                OfficeXmlNode worksheet = WorksheetGridRoot;
                worksheet.Child(spreadsheet, "sheetProtection").Remove();
                worksheet.Child(spreadsheet, "protectedRanges").Remove();
            });
        }
    }
}
