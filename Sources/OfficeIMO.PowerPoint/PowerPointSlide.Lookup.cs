using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public partial class PowerPointSlide {
        /// <summary>
        ///     Retrieves a shape by its name.
        /// </summary>
        public PowerPointShape? GetShape(string name) {
            ArgumentNullException.ThrowIfNull(name);

            return ShapeList.FirstOrDefault(s => s.Name == name);
        }

        /// <summary>
        ///     Retrieves a shape by name, optionally using case-insensitive comparison.
        /// </summary>
        public PowerPointShape? GetShapeByName(string name, bool ignoreCase = false) {
            ArgumentNullException.ThrowIfNull(name);

            StringComparison comparison = ignoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;
            return ShapeList.FirstOrDefault(shape => string.Equals(shape.Name, name, comparison));
        }

        /// <summary>
        ///     Attempts to retrieve a shape by name.
        /// </summary>
        public bool TryGetShapeByName(string name, out PowerPointShape? shape, bool ignoreCase = false) {
            shape = GetShapeByName(name, ignoreCase);
            return shape != null;
        }

        /// <summary>
        ///     Retrieves a typed shape by name, optionally using case-insensitive comparison.
        /// </summary>
        public T? GetShapeByName<T>(string name, bool ignoreCase = false) where T : PowerPointShape {
            return GetShapeByName(name, ignoreCase) as T;
        }

        /// <summary>
        ///     Attempts to retrieve a typed shape by name.
        /// </summary>
        public bool TryGetShapeByName<T>(string name, out T? shape, bool ignoreCase = false) where T : PowerPointShape {
            shape = GetShapeByName<T>(name, ignoreCase);
            return shape != null;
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
        ///     Replaces literal text in the slide's textboxes and, by default, its table cells.
        /// </summary>
        /// <param name="text">Text to find.</param>
        /// <param name="replacement">Replacement text; <c>null</c> removes each match.</param>
        /// <param name="options">Comparison settings and scope. <c>null</c> matches ordinally, ignoring case, inside or across words, in textboxes and tables but not notes.</param>
        /// <returns>The number of replaced matches.</returns>
        /// <remarks>
        ///     In textboxes and table cells, a match can span adjacent runs within one paragraph, and the replacement
        ///     takes the formatting of the run where the match starts. Speaker notes are matched and replaced as plain text.
        /// </remarks>
        public int ReplaceAll(string text, string replacement, PowerPointTextSearchOptions? options = null) {
            OfficeTextSearch.ValidateSearchText(text, nameof(text));
            OfficeTextSearch.RequireLiteral(options, "PowerPoint ReplaceAll");
            int count = 0;

            foreach (PowerPointTextBox textBox in TextBoxes) {
                count += textBox.ReplaceAll(text, replacement, options);
            }

            if (options?.IncludeTables ?? true) {
                foreach (PowerPointTable table in Tables) {
                    for (int r = 0; r < table.RowCount; r++) {
                        for (int c = 0; c < table.ColumnCount; c++) {
                            count += table.GetCell(r, c).ReplaceAll(text, replacement, options);
                        }
                    }
                }
            }

            if (options?.IncludeNotes == true && !PartRef.RelatedPart(PowerPointPartRef.NotesSlideRelationshipType).IsNone) {
                string notesText = Notes.Text ?? string.Empty;
                int occurrences = 0;
                string updated = OfficeTextSearch.Replace(notesText, text, replacement, OfficeTextSearch.GetComparison(options), options.WholeWords, ref occurrences);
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
        ///     Retrieves an embedded OLE object by its shape name.
        /// </summary>
        public PowerPointOleObject? GetOleObject(string name) {
            ArgumentNullException.ThrowIfNull(name);
            return OleObjects.FirstOrDefault(ole => ole.Name == name);
        }

        /// <summary>
        ///     Removes the specified shape from the slide.
        /// </summary>
        public void RemoveShape(PowerPointShape shape) {
            ArgumentNullException.ThrowIfNull(shape);

            int index = EnsureShapeOnSlide(shape);
            RemoveShapeElement(shape, index);
        }
    }
}
