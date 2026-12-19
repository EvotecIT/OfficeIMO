namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        /// <summary>
        /// Creates or replaces a custom named style from a standalone definition. Existing cells
        /// using the unchanged named style receive the replacement formatting.
        /// </summary>
        public ExcelNamedStyleInfo DefineNamedStyle(string name, ExcelStyleDefinition definition, bool hidden = false) {
            string normalizedName = ExcelStyleDefinition.ValidateNamedStyleName(name);
            ArgumentNullException.ThrowIfNull(definition);
            ExcelStyleDefinition snapshot = definition.Snapshot();
            return Locking.ExecuteWrite(EnsureLock(), () => {
                ExcelNamedStyleInfo result = EditWorkbookStyles(styles => styles.DefineNamedStyle(normalizedName, snapshot, hidden, EffectiveCreationTheme),
                    createDefaults: true);
                MarkPackageDirty();
                return result;
            });
        }
    }
}
