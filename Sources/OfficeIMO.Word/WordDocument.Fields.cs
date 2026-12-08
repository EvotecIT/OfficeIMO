namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Inspects simple and complex Word fields across the main document, headers, footers, footnotes and endnotes.
        /// </summary>
        /// <returns>A deterministic read-only field inventory with raw instructions, parsed tokens, result text and location metadata.</returns>
        public IReadOnlyList<WordFieldInfo> InspectFields() {
            return WordFieldInventory.Inspect(this);
        }

        /// <summary>
        /// Refreshes every field result OfficeIMO can evaluate deterministically and returns per-field diagnostics.
        /// </summary>
        /// <param name="options">Options controlling which fields are refreshed and how. Omit to refresh every supported field
        /// with the current local date and time.</param>
        /// <returns>A report describing updated, skipped, unsupported and malformed fields.</returns>
        /// <remarks>Locked fields, fields inside a locked table of contents and <c>PAGE</c> fields outside the body, such as
        /// header and footer page numbers, keep their results. A table of contents is
        /// regenerated only when <see cref="WordFieldUpdateOptions.UpdateTablesOfContents"/> or
        /// <see cref="WordFieldUpdateOptions.TablesOfContentsOnly"/> is set. Otherwise it is reported as skipped and left as it is,
        /// together with <c>Settings.UpdateFieldsOnOpen</c>: a table of contents added with OfficeIMO asks Word to rebuild it on open
        /// until it is regenerated (unless a table of contents is locked or the caller set <c>Settings.UpdateFieldsOnOpen</c>),
        /// and one in a loaded document may not. Set <c>Settings.UpdateFieldsOnOpen</c> to have Word rebuild it.</remarks>
        public WordFieldUpdateReport UpdateFields(WordFieldUpdateOptions? options = null) {
            return WordFieldUpdater.Update(this, options ?? WordFieldUpdateOptions.Default);
        }
    }
}
