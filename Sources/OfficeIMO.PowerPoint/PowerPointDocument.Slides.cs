namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointDocument {
        /// <summary>
        ///     Adds a new slide using the specified master and layout indexes.
        /// </summary>
        /// <param name="masterIndex">Index of the slide master.</param>
        /// <param name="layoutIndex">Index of the slide layout.</param>
        [PowerForge.Fluent.FluentScope]
        public PowerPointSlide AddSlide(int masterIndex = 0, int layoutIndex = 0) {
            EnsureWritableForSave();
            return AddPackageSlides(1, masterIndex, layoutIndex, useBatchRelationshipIds: false, CancellationToken.None)[0];
        }

        /// <summary>
        ///     Removes the slide at the specified index.
        /// </summary>
        /// <param name="index">Index of the slide to remove.</param>
        public void RemoveSlide(int index) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, Slides.Count);
            EnsureWritableForSave();
            if (EditablePackage == null) throw new InvalidOperationException("The presentation does not have an editable package.");
            if (!TryRemovePackageSlide(index))
                throw new InvalidDataException("The slide or its related parts could not be removed safely.");
        }

        private void ValidateSlideIndex(int index) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, Slides.Count);
        }

        /// <summary>
        ///     Moves a slide from one index to another.
        /// </summary>
        /// <param name="index">Current zero-based index of the slide.</param>
        /// <param name="newIndex">Zero-based index the slide moves to.</param>
        public void MoveSlide(int index, int newIndex) {
            ArgumentOutOfRangeException.ThrowIfNegative(index);
            int count = Slides.Count;
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, count);

            ArgumentOutOfRangeException.ThrowIfNegative(newIndex);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(newIndex, count);
            if (index != newIndex) MovePackageSlide(index, newIndex);
        }

        /// <summary>
        ///     Duplicates a slide and inserts it into the presentation.
        /// </summary>
        /// <param name="index">Index of the slide to duplicate.</param>
        /// <param name="insertAt">Index where the duplicate should be inserted. Defaults to index + 1.</param>
        public PowerPointSlide DuplicateSlide(int index, int? insertAt = null) {
            ValidateSlideIndex(index);
            ArgumentOutOfRangeException.ThrowIfNegative(insertAt ?? 0, nameof(insertAt));
            ArgumentOutOfRangeException.ThrowIfGreaterThan(insertAt ?? 0, Slides.Count, nameof(insertAt));
            EnsureWritableForSave();
            PowerPointSlide original = Slides[index], copy = DuplicatePackageSlide(index, insertAt ?? index + 1);
            if (_fittedTextBoxes != null) CopyTextFitting(original.Shapes, copy.Shapes);
            return copy;
        }

        /// <summary>
        ///     Imports a slide from another presentation and inserts it into the current presentation.
        /// </summary>
        /// <param name="sourcePresentation">Presentation to import from.</param>
        /// <param name="sourceIndex">Index of the slide to import.</param>
        /// <param name="insertAt">Index where the imported slide should be inserted. Defaults to end.</param>
        /// <remarks>Listed target slides reachable through internal slide links are imported once so the links remain valid.</remarks>
        public PowerPointSlide ImportSlide(PowerPointDocument sourcePresentation,
            int sourceIndex, int? insertAt = null) => ImportSlideCore(
                sourcePresentation, new[] { sourceIndex }, insertAt,
                includeLinkedSlides: true)[0];

        internal PowerPointSlide ImportSlideForExport(
            PowerPointDocument sourcePresentation, int sourceIndex) =>
            ImportSlideCore(sourcePresentation, new[] { sourceIndex },
                insertAt: null, includeLinkedSlides: false)[0];

        /// <summary>Imports selected slides together, preserving links between them without duplicate imports.</summary>
        /// <param name="sourcePresentation">The source document, which may also be this document.</param>
        /// <param name="sourceIndices">Zero-based source positions, in the requested order. Repeated positions are imported once.</param>
        /// <param name="insertAt">Zero-based insertion position; omission appends.</param>
        /// <returns>The requested native slides in selection order. Linked dependencies are imported once after them.</returns>
        public IReadOnlyList<PowerPointSlide> ImportSlides(PowerPointDocument sourcePresentation,
            IEnumerable<int> sourceIndices, int? insertAt = null) =>
            ImportSlideCore(sourcePresentation, sourceIndices, insertAt, includeLinkedSlides: true);

        private IReadOnlyList<PowerPointSlide> ImportSlideCore(
            PowerPointDocument sourcePresentation, IEnumerable<int> sourceIndices,
            int? insertAt, bool includeLinkedSlides) {
            ThrowIfDisposed();
            ArgumentNullException.ThrowIfNull(sourcePresentation);

            ArgumentNullException.ThrowIfNull(sourceIndices);
            int[] indices = sourceIndices.Distinct().ToArray();
            IReadOnlyList<PowerPointSlide> sourceSlides = sourcePresentation.Slides;
            if (indices.Any(index => index < 0 || index >= sourceSlides.Count))
                throw new ArgumentOutOfRangeException(nameof(sourceIndices));
            int targetCount = Slides.Count;
            int targetIndex = insertAt ?? targetCount;
            if (targetIndex < 0 || targetIndex > targetCount)
                throw new ArgumentOutOfRangeException(nameof(insertAt));
            if (indices.Length == 0) return Array.Empty<PowerPointSlide>();
            if (ReferenceEquals(sourcePresentation, this) && indices.Length == 1)
                return new[] { DuplicateSlide(indices[0], insertAt) };
            EnsureWritableForSave();
            if (EditablePackage == null || sourcePresentation.ReadablePackage == null)
                throw new InvalidOperationException("Importing slides requires readable source and editable destination packages.");
            PowerPointSlide[] requestedSources = indices.Select(index => sourceSlides[index]).ToArray();
            return TryImportPackageSlides(sourcePresentation, requestedSources, targetIndex, includeLinkedSlides)
                ?? throw new InvalidDataException("The source slides or their related parts could not be imported.");
        }
    }
}
