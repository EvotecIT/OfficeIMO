using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Gets whether the worksheet is hidden or very hidden in the workbook.
        /// </summary>
        public bool Hidden => ReadVisibility() is "hidden" or "veryHidden";

        /// <summary>
        /// Gets whether the worksheet is very hidden in the workbook.
        /// </summary>
        public bool VeryHidden => ReadVisibility() == "veryHidden";

        /// <summary>
        /// Hides or shows the worksheet in the workbook.
        /// </summary>
        /// <remarks>
        /// Hiding the active worksheet activates the nearest visible sheet, as Excel does, when another sheet is visible. Excel shows a
        /// workbook whose active tab is hidden by unhiding that tab.
        /// </remarks>
        [PowerForge.Fluent.FluentMutator]
        internal void SetHidden(bool hidden) => SetVisibility(hidden ? "hidden" : null, moveActiveTab: hidden);

        /// <summary>
        /// Makes the worksheet very hidden, or restores it to visible.
        /// </summary>
        /// <param name="veryHidden">Whether to set the worksheet to the very hidden workbook state.</param>
        /// <remarks>Making the active worksheet very hidden activates the nearest visible sheet, as <see cref="SetHidden"/> does.</remarks>
        [PowerForge.Fluent.FluentMutator]
        internal void SetVeryHidden(bool veryHidden) => SetVisibility(veryHidden ? "veryHidden" : null, moveActiveTab: veryHidden);

        /// <summary>
        /// Applies a sheet state read from a source workbook. The source's own workbook view chooses the active
        /// sheet, so this does not move the activation.
        /// </summary>
        internal void ApplyImportedVisibility(bool hidden, bool veryHidden) =>
            SetVisibility(veryHidden ? "veryHidden" : hidden ? "hidden" : null, moveActiveTab: false);

        private string? ReadVisibility() {
            if (_excelDocument.TryReadOwnedSheetVisibility(DeferredEntry, out string? state)) return state;
            return SheetEntryMarkup.Attribute("state");
        }

        private void SetVisibility(string? state, bool moveActiveTab) {
            if (_excelDocument.TrySetOwnedSheetVisibility(DeferredEntry, state, moveActiveTab)) return;
            WriteLockConditional(() => {
                OfficeXmlNode entry = SheetEntryMarkup;
                entry.SetAttribute("state", state);
                ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
                if (moveActiveTab) _excelDocument.MoveActiveTabsOffHiddenSheetsCore(ExcelDocument.GetTabIndex(workbook.Root, entry));
                workbook.SaveRoot();
            });
        }

        internal void SetHiddenWithoutSavingWorkbook(bool hidden) {
            if (Locking.IsNoLock) {
                SheetEntryMarkup.SetAttribute("state", hidden ? "hidden" : null);
                MarkRequiresSavePreparation();
                return;
            }

            WriteLockConditional(() => SheetEntryMarkup.SetAttribute("state", hidden ? "hidden" : null));
        }
    }
}
