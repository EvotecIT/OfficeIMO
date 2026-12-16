namespace OfficeIMO.Word {
    // Convenience helpers for addressing section-scoped headers/footers from the document root.
    public partial class WordDocument {
        /// <summary>
        /// Returns the header for a specific section index (use -1 to target the last section).
        /// </summary>
        public WordHeader? GetHeaderForSection(int sectionIndex, OfficeHeaderFooterKind type) {
            if (this.Sections.Count == 0) throw new InvalidOperationException("Document has no sections.");
            if (sectionIndex < 0) sectionIndex = this.Sections.Count - 1;
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(sectionIndex, this.Sections.Count);
            return this.Sections[sectionIndex].PageSetup.GetHeader(type);
        }
        /// <summary>
        /// Returns the default header for a specific section index.
        /// </summary>
        /// <param name="sectionIndex">Index of the section or -1 for the last section.</param>
#pragma warning disable RS0027 // Overloads differ by required parameters; optional ones stay last.
        public WordHeader? GetHeaderForSection(int sectionIndex = -1) => GetHeaderForSection(sectionIndex, OfficeHeaderFooterKind.Default);
#pragma warning restore RS0027

        /// <summary>
        /// Returns the footer for a specific section index (use -1 to target the last section).
        /// </summary>
        public WordFooter? GetFooterForSection(int sectionIndex, OfficeHeaderFooterKind type) {
            if (this.Sections.Count == 0) throw new InvalidOperationException("Document has no sections.");
            if (sectionIndex < 0) sectionIndex = this.Sections.Count - 1;
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(sectionIndex, this.Sections.Count);
            return this.Sections[sectionIndex].PageSetup.GetFooter(type);
        }
        /// <summary>
        /// Returns the default footer for a specific section index.
        /// </summary>
        /// <param name="sectionIndex">Index of the section or -1 for the last section.</param>
#pragma warning disable RS0027 // Overloads differ by required parameters; optional ones stay last.
        public WordFooter? GetFooterForSection(int sectionIndex = -1) => GetFooterForSection(sectionIndex, OfficeHeaderFooterKind.Default);
#pragma warning restore RS0027
    }
}
