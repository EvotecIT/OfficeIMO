namespace OfficeIMO.Word {
    public partial class WordDocument {
        /// <summary>
        /// Removes headers from every section. When no <paramref name="kinds"/> are given all headers are removed.
        /// </summary>
        /// <param name="kinds">Header kinds to remove.</param>
        public void RemoveHeaders(params OfficeHeaderFooterKind[] kinds) => RemoveRunningStories(header: true, kinds);

        /// <summary>
        /// Removes footers from every section. When no <paramref name="kinds"/> are given all footers are removed.
        /// </summary>
        /// <param name="kinds">Footer kinds to remove.</param>
        public void RemoveFooters(params OfficeHeaderFooterKind[] kinds) => RemoveRunningStories(header: false, kinds);

        private void RemoveRunningStories(bool header, OfficeHeaderFooterKind[] kinds) {
            if (!TryRemoveOwnedRunningStories(header, kinds)) {
                if (IsDisposed) throw new ObjectDisposedException(nameof(WordDocument));
                throw new InvalidOperationException(header ? "A read-only document's headers cannot be removed." : "A read-only document's footers cannot be removed.");
            }
        }
    }
}
