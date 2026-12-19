using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;

namespace OfficeIMO.OneNote;

/// <summary>Validates recursive public-model relationships before native serialization mutates or descends into them.</summary>
internal static class OneNoteWriteModelValidator {
    internal static void ValidateSection(
        OneNoteSection section,
        int maxPageRelationshipDepth,
        int maxContentDepth) {
        ArgumentNullException.ThrowIfNull(section);
        var state = new ValidationState(
            OneNoteSaveOptions.DefaultMaxSectionGroupDepth,
            maxPageRelationshipDepth,
            maxContentDepth,
            validateSectionContent: true);
        state.ValidateSection(section);
    }

    internal static void ValidateNotebook(
        OneNoteNotebook notebook,
        OneNoteSaveOptions options,
        bool validateSectionContent) {
        ArgumentNullException.ThrowIfNull(notebook);
        ArgumentNullException.ThrowIfNull(options);
        if (validateSectionContent ? !notebook.IsContentComplete : !notebook.IsRootTableOfContentsComplete) {
            throw new OneNoteFormatException("ONENOTE_WRITE_INCOMPLETE_NOTEBOOK",
                "The source notebook is incomplete. Reload all source sections and section groups before saving the native artifact.");
        }
        var state = new ValidationState(
            options.MaxSectionGroupDepth,
            options.MaxPageRelationshipDepth,
            options.MaxContentDepth,
            validateSectionContent);
        foreach (OneNoteSection section in notebook.Sections) state.ValidateSection(section);
        foreach (OneNoteSectionGroup group in notebook.SectionGroups) state.ValidateGroup(group, 1);
    }

    internal static void NormalizeTableForWrite(OneNoteTable table) {
        if (table.Rows.Count == 0) {
            throw new OneNoteFormatException("ONENOTE_WRITE_TABLE_ROWS", "A native OneNote table requires at least one row.");
        }
        int columns = table.Rows[0].Cells.Count;
        if (columns == 0 || columns > byte.MaxValue) {
            throw new OneNoteFormatException(
                "ONENOTE_WRITE_TABLE_COLUMNS",
                "A native OneNote table requires from 1 through 255 columns.");
        }
        if (table.Rows.Any(row => row.Cells.Count != columns)) {
            throw new OneNoteFormatException(
                "ONENOTE_WRITE_TABLE_TOPOLOGY",
                "Every native OneNote table row must contain the same number of cells.");
        }
        if (table.ColumnWidthsHalfInches.Count == 0) {
            for (int index = 0; index < columns; index++) table.ColumnWidthsHalfInches.Add(1D);
        }
        if (table.ColumnWidthsHalfInches.Count != columns) {
            throw new OneNoteFormatException(
                "ONENOTE_WRITE_TABLE_WIDTHS",
                "Native OneNote table column widths must contain exactly one value per column.");
        }
        foreach (double width in table.ColumnWidthsHalfInches) {
            if (double.IsNaN(width) || double.IsInfinity(width) || width < 1D) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_TABLE_WIDTH",
                    "Every native OneNote table column width must be a finite value of at least one half-inch unit.");
            }
        }
    }

    private sealed class ValidationState {
        private readonly int _maxSectionGroupDepth;
        private readonly int _maxPageRelationshipDepth;
        private readonly int _maxContentDepth;
        private readonly bool _validateSectionContent;
        private readonly HashSet<OneNoteSectionGroup> _activeGroups = new HashSet<OneNoteSectionGroup>(ReferenceComparer<OneNoteSectionGroup>.Instance);
        private readonly HashSet<OneNoteSectionGroup> _visitedGroups = new HashSet<OneNoteSectionGroup>(ReferenceComparer<OneNoteSectionGroup>.Instance);
        private readonly HashSet<OneNoteSection> _visitedSections = new HashSet<OneNoteSection>(ReferenceComparer<OneNoteSection>.Instance);
        private readonly HashSet<OneNotePage> _activePages = new HashSet<OneNotePage>(ReferenceComparer<OneNotePage>.Instance);
        private readonly HashSet<OneNotePage> _visitedPages = new HashSet<OneNotePage>(ReferenceComparer<OneNotePage>.Instance);
        private readonly HashSet<OneNoteElement> _activeElements = new HashSet<OneNoteElement>(ReferenceComparer<OneNoteElement>.Instance);
        private readonly HashSet<OneNoteElement> _visitedElements = new HashSet<OneNoteElement>(ReferenceComparer<OneNoteElement>.Instance);
        private readonly HashSet<OneNoteTableRow> _visitedTableRows = new HashSet<OneNoteTableRow>(ReferenceComparer<OneNoteTableRow>.Instance);
        private readonly HashSet<OneNoteTableCell> _visitedTableCells = new HashSet<OneNoteTableCell>(ReferenceComparer<OneNoteTableCell>.Instance);

        internal ValidationState(
            int maxSectionGroupDepth,
            int maxPageRelationshipDepth,
            int maxContentDepth,
            bool validateSectionContent) {
            _maxSectionGroupDepth = maxSectionGroupDepth;
            _maxPageRelationshipDepth = maxPageRelationshipDepth;
            _maxContentDepth = maxContentDepth;
            _validateSectionContent = validateSectionContent;
        }

        internal void ValidateSection(OneNoteSection section) {
            if (section == null) {
                throw new OneNoteFormatException("ONENOTE_WRITE_NULL_SECTION", "A OneNote notebook hierarchy cannot contain a null section.");
            }
            if (!_visitedSections.Add(section)) {
                throw new OneNoteFormatException("ONENOTE_WRITE_SHARED_SECTION", "A OneNote section instance can appear in only one notebook location.");
            }
            if (section.SensitivityLabelInfo != null) {
                throw new OneNoteFormatException("ONENOTE_WRITE_SENSITIVITY_LABEL",
                    "The section was protected by a sensitivity label, which the writer cannot apply. Set SensitivityLabelInfo to null to save it without the label.");
            }
            if (_validateSectionContent) {
                if (!section.IsContentComplete) {
                    throw new OneNoteFormatException("ONENOTE_WRITE_INCOMPLETE_SECTION",
                        "The source section content was not loaded. Open the complete section before saving it.");
                }
                foreach (OneNotePage page in section.Pages) ValidatePage(page, 1);
            }
        }

        internal void ValidateGroup(OneNoteSectionGroup group, int depth) {
            if (group == null) {
                throw new OneNoteFormatException("ONENOTE_WRITE_NULL_GROUP", "A OneNote notebook hierarchy cannot contain a null section group.");
            }
            if (_validateSectionContent && !group.IsContentComplete) {
                throw new OneNoteFormatException("ONENOTE_WRITE_INCOMPLETE_GROUP",
                    "The source section group was not fully loaded. Open the complete group before saving it.");
            }
            if (depth > _maxSectionGroupDepth) {
                throw OneNoteInput.Limit("ONENOTE_WRITE_GROUP_DEPTH", nameof(OneNoteSaveOptions.MaxSectionGroupDepth), _maxSectionGroupDepth, "The section-group nesting depth limit was exceeded.");
            }
            if (_activeGroups.Contains(group)) {
                throw new OneNoteFormatException("ONENOTE_WRITE_GROUP_CYCLE", "Section-group relationships must not contain cycles.");
            }
            if (!_visitedGroups.Add(group)) {
                throw new OneNoteFormatException("ONENOTE_WRITE_SHARED_GROUP", "A section-group instance can appear in only one notebook location.");
            }

            _activeGroups.Add(group);
            try {
                foreach (OneNoteSection section in group.Sections) ValidateSection(section);
                foreach (OneNoteSectionGroup child in group.SectionGroups) ValidateGroup(child, depth + 1);
            } finally {
                _activeGroups.Remove(group);
            }
        }

        internal void ValidatePage(OneNotePage page, int depth) {
            if (page == null) {
                throw new OneNoteFormatException("ONENOTE_WRITE_NULL_PAGE", "A OneNote page relationship cannot contain null.");
            }
            if (depth > _maxPageRelationshipDepth) {
                throw OneNoteInput.Limit(
                    "ONENOTE_WRITE_PAGE_DEPTH", nameof(OneNoteSaveOptions.MaxPageRelationshipDepth), _maxPageRelationshipDepth,
                    "The conflict and version-history page relationship depth limit was exceeded.");
            }
            if (_activePages.Contains(page)) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_PAGE_CYCLE",
                    "Conflict and version-history page relationships must not contain cycles.");
            }
            if (!_visitedPages.Add(page)) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_SHARED_PAGE",
                    "A OneNote page instance can appear in only one section or related-page location.");
            }

            if (page.PageSize.HasValue && ((int)page.PageSize.Value < 0 || (int)page.PageSize.Value > (int)OneNotePageSize.Custom)) {
                throw new OneNoteFormatException("ONENOTE_WRITE_PAGE_SIZE", "The native OneNote page-size value is not supported.");
            }
            OneNotePageGeometry.NormalizeForWrite(page);
            ValidatePositive(page.WidthHalfInches, "page width");
            ValidatePositive(page.HeightHalfInches, "page height");
            ValidateNonNegative(page.Margins.LeftHalfInches, "left page margin");
            ValidateNonNegative(page.Margins.RightHalfInches, "right page margin");
            ValidateNonNegative(page.Margins.TopHalfInches, "top page margin");
            ValidateNonNegative(page.Margins.BottomHalfInches, "bottom page margin");
            ValidateFinite(page.Margins.OriginXHalfInches, "horizontal page-margin origin");
            ValidateFinite(page.Margins.OriginYHalfInches, "vertical page-margin origin");
            if (page.Orientation.HasValue && page.Orientation != OfficePageOrientation.Portrait && page.Orientation != OfficePageOrientation.Landscape) {
                throw new OneNoteFormatException("ONENOTE_WRITE_PAGE_ORIENTATION", "The native OneNote page orientation is not supported.");
            }

            _activePages.Add(page);
            try {
                foreach (OneNoteElement element in page.DirectContent) ValidateElement(element, 2);
                foreach (OneNoteOutline outline in page.Outlines) ValidateElement(outline, 1);
                foreach (OneNotePage conflict in page.ConflictPages) ValidatePage(conflict, depth + 1);
                foreach (OneNotePage version in page.VersionHistory) ValidatePage(version, depth + 1);
            } finally {
                _activePages.Remove(page);
            }
        }

        private void ValidateElement(OneNoteElement element, int depth) {
            if (element == null) {
                throw new OneNoteFormatException("ONENOTE_WRITE_NULL_CONTENT", "OneNote content collections cannot contain null.");
            }
            if (depth > _maxContentDepth) {
                throw OneNoteInput.Limit(
                    "ONENOTE_WRITE_CONTENT_DEPTH", nameof(OneNoteSaveOptions.MaxContentDepth), _maxContentDepth,
                    "The recursive OneNote content depth limit was exceeded.");
            }
            if (_activeElements.Contains(element)) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_CONTENT_CYCLE",
                    "Outlines, paragraphs, and table cells must not contain cyclic content relationships.");
            }
            if (!_visitedElements.Add(element)) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_SHARED_CONTENT",
                    "A OneNote content element instance can appear in only one location.");
            }

            ValidateLayout(element.Layout);

            _activeElements.Add(element);
            try {
                if (element is OneNoteParagraph paragraph) {
                    ValidateList(paragraph.List);
                    foreach (OneNoteTextRun run in paragraph.Runs) {
                        if (run == null) {
                            throw new OneNoteFormatException("ONENOTE_WRITE_NULL_TEXT_RUN", "A OneNote paragraph cannot contain a null text run.");
                        }
                        if (run.MathExpression != null) ValidateMathExpression(run.MathExpression);
                    }
                    foreach (OneNoteElement child in paragraph.Children) ValidateElement(child, depth + 1);
                } else if (element is OneNoteMath math) {
                    ValidateMathExpression(math.GetExpression());
                } else if (element is OneNoteMedia media) {
                    ValidateMedia(media);
                } else if (element is OneNoteOutline outline) {
                    ValidateList(outline.WrapperList);
                    ValidateListSpacing(outline.ListSpacingHalfInches);
                    ValidateIndents(outline.IndentDistancesHalfInches);
                    foreach (OneNoteElement child in outline.Children) ValidateElement(child, depth + 1);
                } else if (element is OneNoteTable table) {
                    foreach (OneNoteTableRow row in table.Rows) {
                        if (row == null) {
                            throw new OneNoteFormatException("ONENOTE_WRITE_NULL_TABLE_ROW", "A OneNote table cannot contain a null row.");
                        }
                        if (!_visitedTableRows.Add(row)) {
                            throw new OneNoteFormatException(
                                "ONENOTE_WRITE_SHARED_TABLE_ROW",
                                "A OneNote table row instance can appear in only one location.");
                        }
                        foreach (OneNoteTableCell cell in row.Cells) {
                            if (cell == null) {
                                throw new OneNoteFormatException("ONENOTE_WRITE_NULL_TABLE_CELL", "A OneNote table row cannot contain a null cell.");
                            }
                            if (!_visitedTableCells.Add(cell)) {
                                throw new OneNoteFormatException(
                                    "ONENOTE_WRITE_SHARED_TABLE_CELL",
                                    "A OneNote table cell instance can appear in only one location.");
                            }
                            ValidateIndents(cell.IndentDistancesHalfInches);
                            foreach (OneNoteElement child in cell.Content) ValidateElement(child, depth + 1);
                        }
                    }
                    NormalizeTableForWrite(table);
                }
            } finally {
                _activeElements.Remove(element);
            }
        }

        private static void ValidateListSpacing(double? spacing) {
            if (spacing.HasValue && !(spacing.Value >= 0.2 && spacing.Value <= 20)) {
                throw new OneNoteFormatException("ONENOTE_WRITE_LIST_SPACING", "OneNote list spacing must be from 0.2 through 20 half-inch units.");
            }
        }

        private static void ValidateIndents(IList<double> indents) {
            if (indents.Count > byte.MaxValue || indents.Any(value => double.IsNaN(value) || value < 0 || value > float.MaxValue)) {
                // Stored as 32-bit floats, so a larger value would be written as infinity.
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_INDENT_DISTANCES",
                    "OneNote indent distances must be at most 255 non-negative values that fit a 32-bit float.");
            }
        }

        private static void ValidateList(OneNoteListFormat? list) {
            ValidateListSpacing(list?.SpacingHalfInches);
            if (list != null && (list.Level < 0 || list.Level > OneNoteListFormat.MaxLevel)) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_LIST_LEVEL",
                    "A native OneNote list level must be from 0 through " + OneNoteListFormat.MaxLevel + ".");
            }
        }

        private static void ValidateMedia(OneNoteMedia media) {
            if (media.RecordingKind != OneNoteMediaKind.Unknown &&
                media.RecordingKind != OneNoteMediaKind.Audio &&
                media.RecordingKind != OneNoteMediaKind.Video) {
                throw new OneNoteFormatException("ONENOTE_WRITE_MEDIA_KIND", "The OneNote recording kind is not supported.");
            }
            if (media.RecordingId == Guid.Empty) {
                throw new OneNoteFormatException("ONENOTE_WRITE_MEDIA_ID", "A OneNote recording identifier cannot be the empty GUID.");
            }
            if (media.Duration.HasValue &&
                (media.Duration.Value < TimeSpan.Zero || media.Duration.Value.TotalMilliseconds > uint.MaxValue)) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_MEDIA_DURATION",
                    "A OneNote recording duration must fit the native unsigned millisecond value.");
            }

            string extension = Path.GetExtension(media.FileName ?? media.SourcePath ?? string.Empty).ToLowerInvariant();
            OneNoteMediaKind extensionKind;
            switch (extension) {
                case ".wma":
                case ".mp3":
                case ".wav": extensionKind = OneNoteMediaKind.Audio; break;
                case ".wmv":
                case ".avi":
                case ".mpg":
                case ".mpeg":
                case ".mp4": extensionKind = OneNoteMediaKind.Video; break;
                default: extensionKind = OneNoteMediaKind.Unknown; break;
            }
            if (extensionKind == OneNoteMediaKind.Unknown) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_MEDIA_EXTENSION",
                    "A OneNote media element requires a .wma, .mp3, .wav, .wmv, .avi, .mpg, .mpeg, or .mp4 file name.");
            }
            if (media.RecordingKind != OneNoteMediaKind.Unknown && media.RecordingKind != extensionKind) {
                throw new OneNoteFormatException(
                    "ONENOTE_WRITE_MEDIA_EXTENSION",
                    "The OneNote recording kind does not match its supported file extension.");
            }
        }

        private static void ValidateMathExpression(OfficeMathExpression root) {
            var stack = new Stack<KeyValuePair<OfficeMathExpression, int>>();
            stack.Push(new KeyValuePair<OfficeMathExpression, int>(root, 1));
            while (stack.Count > 0) {
                KeyValuePair<OfficeMathExpression, int> current = stack.Pop();
                if (current.Value > OfficeMathMarkup.DefaultMaxParseDepth) {
                    throw new OneNoteFormatException(
                        "ONENOTE_WRITE_MATH_DEPTH",
                        "The native OneNote math nesting depth limit was exceeded.");
                }
                OfficeMathExpression expression = current.Key;
                OneNoteMathNativeCodec.ValidateNativeCharacters(expression);
                if ((expression.Kind == OfficeMathKind.Matrix || expression.Kind == OfficeMathKind.EquationArray) &&
                    expression.ColumnCount > byte.MaxValue) {
                    throw new OneNoteFormatException(
                        "ONENOTE_WRITE_MATH_COLUMNS",
                        "A native OneNote matrix or equation array cannot exceed 255 columns.");
                }
                for (int index = expression.Children.Count - 1; index >= 0; index--) {
                    stack.Push(new KeyValuePair<OfficeMathExpression, int>(expression.Children[index], current.Value + 1));
                }
            }
        }

        private static void ValidateLayout(OneNoteLayout? layout) {
            if (layout == null) return;
            ValidateFinite(layout.XHalfInches, "layout X offset");
            ValidateFinite(layout.YHalfInches, "layout Y offset");
            ValidateNonNegative(layout.WidthHalfInches, "layout width");
            ValidateNonNegative(layout.HeightHalfInches, "layout height");
            ValidateNonNegative(layout.MinimumWidthHalfInches, "minimum outline width");
        }

        private static void ValidatePositive(double? value, string name) {
            ValidateFinite(value, name);
            if (value.HasValue && value.Value <= 0D) {
                throw new OneNoteFormatException("ONENOTE_WRITE_LAYOUT_VALUE", "A OneNote " + name + " must be greater than zero.");
            }
        }

        private static void ValidateNonNegative(double? value, string name) {
            ValidateFinite(value, name);
            if (value.HasValue && value.Value < 0D) {
                throw new OneNoteFormatException("ONENOTE_WRITE_LAYOUT_VALUE", "A OneNote " + name + " cannot be negative.");
            }
        }

        private static void ValidateFinite(double? value, string name) {
            if (value.HasValue && (double.IsNaN(value.Value) || double.IsInfinity(value.Value))) {
                throw new OneNoteFormatException("ONENOTE_WRITE_LAYOUT_VALUE", "A OneNote " + name + " must be finite.");
            }
        }
    }

    private sealed class ReferenceComparer<T> : IEqualityComparer<T> where T : class {
        internal static readonly ReferenceComparer<T> Instance = new ReferenceComparer<T>();

        public bool Equals(T? left, T? right) => ReferenceEquals(left, right);

        public int GetHashCode(T value) => RuntimeHelpers.GetHashCode(value);
    }
}
