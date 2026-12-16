using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        ///     Retrieves the first shape with the given name, or null when none has it.
        /// </summary>
        /// <param name="name">The shape name.</param>
        /// <param name="comparison">How names are compared. Ordinal by default.</param>
        public PowerPointShape? GetShape(string name, StringComparison comparison = StringComparison.Ordinal) {
            ArgumentNullException.ThrowIfNull(name);

            return ShapeList.FirstOrDefault(shape => string.Equals(shape.Name, name, comparison));
        }

        /// <summary>
        ///     Retrieves a shape by its non-visual drawing identifier.
        /// </summary>
        public PowerPointShape? GetShapeById(uint id) {
            return ShapeList.FirstOrDefault(shape => shape.Id == id);
        }

        /// <summary>
        ///     Retrieves a typed shape by its non-visual drawing identifier.
        /// </summary>
        public T? GetShapeById<T>(uint id) where T : PowerPointShape {
            return GetShapeById(id) as T;
        }

        /// <summary>
        ///     Retrieves a textbox by its name.
        /// </summary>
        public PowerPointTextBox? GetTextBox(string name) {
            ArgumentNullException.ThrowIfNull(name);

            return TextBoxes.FirstOrDefault(tb => tb.Name == name);
        }

        /// <summary>
        ///     Retrieves an image by its name.
        /// </summary>
        public PowerPointImage? GetImage(string name) {
            ArgumentNullException.ThrowIfNull(name);

            return Images.FirstOrDefault(p => p.Name == name);
        }

        /// <summary>
        ///     Retrieves a table by its name.
        /// </summary>
        public PowerPointTable? GetTable(string name) {
            ArgumentNullException.ThrowIfNull(name);

            return Tables.FirstOrDefault(t => t.Name == name);
        }

        /// <summary>
        ///     Replaces text in the slide's textboxes and, by default, its table cells; options can select regular-expression matching.
        /// </summary>
        /// <param name="text">Text to find.</param>
        /// <param name="replacement">Replacement text; <c>null</c> removes each match.</param>
        /// <param name="options">Comparison settings. Use <see cref="PowerPointTextSearchOptions"/> to change the table and notes scope. <c>null</c> matches ordinally, ignoring case, inside or across words, in textboxes and tables but not notes.</param>
        /// <returns>The number of replaced matches.</returns>
        /// <remarks>
        ///     In textboxes and table cells, a match can span adjacent runs within one paragraph, and the replacement
        ///     takes the formatting of the run where the match starts. Speaker notes are matched and replaced as plain text.
        /// </remarks>
        public int ReplaceAll(string text, string replacement, OfficeTextSearchOptions? options = null) {
            OfficeTextSearch.ValidateSearchText(text, nameof(text));
            int count = 0;

            foreach (PowerPointTextBox textBox in TextBoxes) {
                count += textBox.ReplaceAll(text, replacement, options);
            }

            if (options is not PowerPointTextSearchOptions { IncludeTables: false }) {
                foreach (PowerPointTable table in Tables) {
                    for (int r = 0; r < table.RowCount; r++) {
                        for (int c = 0; c < table.ColumnCount; c++) {
                            count += table.GetCell(r, c).ReplaceAll(text, replacement, options);
                        }
                    }
                }
            }

            if (options is PowerPointTextSearchOptions { IncludeNotes: true } && !PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType).IsNone) {
                string notesText = Notes.Text ?? string.Empty;
                int occurrences = 0;
                string updated = OfficeTextSearch.Replace(notesText, text, replacement, options, ref occurrences);
                if (occurrences > 0) {
                    Notes.Text = updated;
                    count += occurrences;
                }
            }

            return count;
        }

        /// <summary>
        ///     Retrieves a chart by its name.
        /// </summary>
        public PowerPointChart? GetChart(string name) {
            ArgumentNullException.ThrowIfNull(name);

            return Charts.FirstOrDefault(c => c.Name == name);
        }

        /// <summary>
        ///     Retrieves an embedded or linked object by its shape name.
        /// </summary>
        public PowerPointEmbeddedObject? GetEmbeddedObject(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return EmbeddedObjects.FirstOrDefault(ole => ole.Name == name);
        }

        /// <summary>
        ///     Removes the specified shape from the slide.
        /// </summary>
        internal void RemoveShape(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            RemoveShapeElement(shape, index);
        }
    }
}
