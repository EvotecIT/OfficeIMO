namespace OfficeIMO.Word {
    // Creates header and footer stories and revision identifiers.
    internal static partial class WordHeadersAndFooters {
        internal static void AddReferences(WordSection section, OfficeHeaderFooterKind type) {
            AddReference(section, header: true, type);
            AddReference(section, header: false, type);
        }

        /// <summary>Adds a header or footer of <paramref name="type"/> to the section unless it already has one.</summary>
        internal static void AddReference(WordSection section, bool header, OfficeHeaderFooterKind type) {
            if (!section.TryAddOwnedStory(header, WordSection.RunningStoryTypeToken(type))) {
                throw new ObjectDisposedException(nameof(WordDocument));
            }
        }

        /// <summary>
        /// Generate a unique rsid
        /// </summary>
        /// <returns></returns>
        internal static string GenerateRsid() {
            // Generate a unique rsid using a GUID
            return Guid.NewGuid().ToString("N").Substring(0, 8).ToUpper();
        }

        private static int _revisionIdCounter;

        /// <summary>
        /// Generate a unique revision id used by inserted and deleted run elements.
        /// </summary>
        /// <returns>Revision identifier as decimal string.</returns>
        internal static string GenerateRevisionId() {
            return System.Threading.Interlocked.Increment(ref _revisionIdCounter).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
    }
}
