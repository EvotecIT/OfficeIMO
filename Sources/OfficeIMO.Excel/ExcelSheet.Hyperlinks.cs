using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        internal static string EscapeSheetNameForLink(string name) {
            return (name ?? string.Empty).Replace("'", "''");
        }
        /// <summary>
        /// Sets an external hyperlink on a single cell. If <paramref name="display"/> is null or empty, the URL is shown.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="display">Optional display text. When null/empty, the URL is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        internal void SetHyperlink(int row, int column, string url, string? display = null, bool style = true) {
            SetHyperlink(row, column, url, display, style, tooltip: null);
        }

        /// <summary>
        /// Sets an external hyperlink on a single cell. If <paramref name="display"/> is null or empty, the URL is shown.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="display">Optional display text. When null/empty, the URL is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        /// <param name="tooltip">Optional ScreenTip text shown by spreadsheet applications.</param>
        internal void SetHyperlink(int row, int column, string url, string? display, bool style, string? tooltip) {
            if (string.IsNullOrWhiteSpace(url)) throw new ArgumentNullException(nameof(url));

            WriteLock(() => {
                string text = string.IsNullOrEmpty(display) ? url : display!;
                ExcelGridCell? cell = null;
                bool buffered = TrySetPendingHyperlinkCell(row, column, text);
                if (!buffered) {
                    cell = GetCell(row, column);
                    // Avoid nested locks: write value using core method
                    CellValueCore(row, column, text);
                }

                var reference = ExcelA1.CellReference(row, column);
                OfficeXmlNode hyperlinks = PrepareHyperlinkContainer(reference);
                AddHyperlinkMarkup(hyperlinks, reference, tooltip,
                    relationshipId: ExcelPartRef.WorksheetForMetadata(this).AddExternalHyperlink(CreateExternalHyperlinkUri(url)));
                if (style) {
                    if (buffered) TryWritePendingCellStyle(row, column, ApplyHyperlinkStyle);
                    else ApplyHyperlinkStyle(cell!);
                }
            });
        }
        /// <example>
        /// sheet.SetHyperlink(2, 1, "https://example.org", display: "Example", style: true);
        /// </example>

        internal void AddExternalHyperlinkReference(string reference, string url, bool style = true, string? tooltip = null) {
            if (string.IsNullOrWhiteSpace(reference)) throw new ArgumentNullException(nameof(reference));
            if (string.IsNullOrWhiteSpace(url)) throw new ArgumentNullException(nameof(url));
            Uri uri = CreateExternalHyperlinkUri(url);

            WriteLock(() => {
                OfficeXmlNode hyperlinks = PrepareHyperlinkContainer(reference);
                AddHyperlinkMarkup(hyperlinks, reference, tooltip,
                    relationshipId: ExcelPartRef.WorksheetForMetadata(this).AddExternalHyperlink(uri));
                if (style) {
                    ApplyHyperlinkStyle(reference);
                }
            });
        }

        /// <summary>
        /// Attaches an external hyperlink to an existing cell without replacing its value or rich-text runs.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="style">When true, applies the cell-level hyperlink style.</param>
        /// <param name="tooltip">Optional ScreenTip text shown by spreadsheet applications.</param>
        internal void SetHyperlinkReference(int row, int column, string url, bool style = true, string? tooltip = null) {
            AddExternalHyperlinkReference(ExcelA1.CellReference(row, column), url, style, tooltip);
        }

        private static Uri CreateExternalHyperlinkUri(string url) {
            if (Uri.TryCreate(url, UriKind.Absolute, out Uri? absoluteUri)) {
                return absoluteUri;
            }

            string normalizedRelativeTarget = url.Replace('\\', '/');
            if (Uri.TryCreate(normalizedRelativeTarget, UriKind.Relative, out Uri? relativeUri)) {
                return relativeUri;
            }

            throw new ArgumentException("Hyperlink URL must be an absolute URI or relative external target.", nameof(url));
        }

        internal void AddInternalHyperlinkReference(string reference, string location, bool style = true, bool normalizeLocation = true, string? tooltip = null) {
            if (string.IsNullOrWhiteSpace(reference)) throw new ArgumentNullException(nameof(reference));
            if (string.IsNullOrWhiteSpace(location)) throw new ArgumentNullException(nameof(location));
            string normalizedLocation = normalizeLocation
                ? SheetNameLookup.NormalizeExistingInternalLocation(_excelDocument.Sheets, location)
                : location;

            WriteLock(() => {
                OfficeXmlNode hyperlinks = PrepareHyperlinkContainer(reference);
                AddHyperlinkMarkup(hyperlinks, reference, tooltip, location: normalizedLocation);
                if (style) {
                    ApplyHyperlinkStyle(reference);
                }
            });
        }

        /// <summary>
        /// Gets worksheet hyperlinks keyed by their A1 cell or range reference.
        /// </summary>
        public IReadOnlyDictionary<string, ExcelHyperlinkInfo> GetHyperlinks() {
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "hyperlinks").FirstOrDefault();
            var result = new Dictionary<string, ExcelHyperlinkInfo>(StringComparer.OrdinalIgnoreCase);
            if (hyperlinks.IsNone) return result;

            var targets = ExcelPartRef.WorksheetForMetadata(this).Hyperlinks()
                .Where(relationship => !string.IsNullOrWhiteSpace(relationship.Id))
                .ToDictionary(relationship => relationship.Id, relationship => relationship.Target, StringComparer.OrdinalIgnoreCase);
            Uri? ResolveTarget(string id) => targets.TryGetValue(id, out Uri? target) ? target : null;
            foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink")) {
                string? reference = hyperlink.Attribute("ref");
                if (string.IsNullOrWhiteSpace(reference)) continue;
                ExcelHyperlinkInfo? snapshot = Utilities.ExcelWorksheetHyperlinkResolver.CreateSnapshot(hyperlink, ResolveTarget);
                if (snapshot != null) result[reference!] = snapshot;
            }

            return result;
        }

        /// <summary>
        /// Sets an external hyperlink using an A1 reference (e.g., "B5").
        /// </summary>
        /// <param name="a1">A1 cell reference without a sheet prefix.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="display">Optional display text. When null/empty, the URL is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        internal void SetHyperlink(string a1, string url, string? display = null, bool style = true) {
            SetHyperlink(a1, url, display, style, tooltip: null);
        }

        /// <summary>
        /// Sets an external hyperlink using an A1 reference (e.g., "B5").
        /// </summary>
        /// <param name="a1">A1 cell reference without a sheet prefix.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="display">Optional display text. When null/empty, the URL is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        /// <param name="tooltip">Optional ScreenTip text shown by spreadsheet applications.</param>
        internal void SetHyperlink(string a1, string url, string? display, bool style, string? tooltip) {
            var col = GetColumnIndex(a1);
            var row = GetRowIndex(a1);
            SetHyperlink(row, col, url, display, style, tooltip);
        }
        /// <example>
        /// sheet.SetHyperlink("B5", "https://contoso.com");
        /// </example>

        /// <summary>
        /// Sets an internal hyperlink (location in this workbook), e.g., "'Sheet1'!A1".
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="location">Target location inside the workbook (e.g., "'Summary'!A1").</param>
        /// <param name="display">Optional display text. When null/empty, <paramref name="location"/> is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        internal void SetInternalLink(int row, int column, string location, string? display = null, bool style = true) {
            SetInternalLink(row, column, location, display, style, tooltip: null);
        }

        /// <summary>
        /// Sets an internal hyperlink (location in this workbook), e.g., "'Sheet1'!A1".
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="location">Target location inside the workbook (e.g., "'Summary'!A1").</param>
        /// <param name="display">Optional display text. When null/empty, <paramref name="location"/> is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        /// <param name="tooltip">Optional ScreenTip text shown by spreadsheet applications.</param>
        internal void SetInternalLink(int row, int column, string location, string? display, bool style, string? tooltip) {
            if (string.IsNullOrWhiteSpace(location)) throw new ArgumentNullException(nameof(location));
            string normalizedLocation = SheetNameLookup.NormalizeExistingInternalLocation(_excelDocument.Sheets, location);
            WriteLock(() => {
                string text = string.IsNullOrEmpty(display) ? normalizedLocation : display!;
                CellValueCore(row, column, text);
                var reference = ExcelA1.CellReference(row, column);
                OfficeXmlNode hyperlinks = PrepareHyperlinkContainer(reference);
                AddHyperlinkMarkup(hyperlinks, reference, tooltip, location: normalizedLocation);
                // Defer save to caller; final document Save() will persist
                var cell = GetCell(row, column);
                if (style) ApplyHyperlinkStyle(cell);
            });
        }
        /// <example>
        /// // Link A2 to the top of Summary sheet
        /// sheet.SetInternalLink(2, 1, "'Summary'!A1", display: "Summary", style: true);
        /// </example>

        /// <summary>
        /// Sets an internal hyperlink to a target sheet and A1 location using safe quoting rules.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="target">Target sheet.</param>
        /// <param name="a1">A1 reference on the target sheet.</param>
        /// <param name="display">Optional display text. When null/empty, the location is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        internal void SetInternalLink(int row, int column, ExcelSheet target, string a1, string? display = null, bool style = true) {
            SetInternalLink(row, column, target, a1, display, style, tooltip: null);
        }

        /// <summary>
        /// Sets an internal hyperlink to a target sheet and A1 location using safe quoting rules.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="target">Target sheet.</param>
        /// <param name="a1">A1 reference on the target sheet.</param>
        /// <param name="display">Optional display text. When null/empty, the location is displayed.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        /// <param name="tooltip">Optional ScreenTip text shown by spreadsheet applications.</param>
        internal void SetInternalLink(int row, int column, ExcelSheet target, string a1, string? display, bool style, string? tooltip) {
            ArgumentNullException.ThrowIfNull(target);
            if (string.IsNullOrWhiteSpace(a1)) throw new ArgumentNullException(nameof(a1));
            string loc = $"'{EscapeSheetNameForLink(target.Name)}'!{a1}";
            SetInternalLink(row, column, loc, display, style, tooltip);
        }

        private void ApplyHyperlinkStyle(ExcelGridCell cell) {
            uint baseStyle = cell.StyleIndex ?? 0U;
            cell.StyleIndex = _excelDocument.EditCellStyles(styles => styles.DeriveFont(baseStyle, font => {
                ExcelStylesheet.SetFontColor(font, new ExcelStyleColor("rgb", "FF0563C1"));
                ExcelStylesheet.SetFontProperty(font, "u", true, "single");
            }));
        }

        private void ApplyHyperlinkStyle(string reference) {
            if (ExcelA1.TryParseCellReferenceFast(reference, out int row, out int column)) {
                ApplyHyperlinkStyle(GetCell(row, column));
                return;
            }

            if (!ExcelA1.TryParseRange(reference, out int startRow, out int startColumn, out int endRow, out int endColumn)) {
                return;
            }

            for (int rowIndex = startRow; rowIndex <= endRow; rowIndex++) {
                for (int columnIndex = startColumn; columnIndex <= endColumn; columnIndex++) {
                    ApplyHyperlinkStyle(GetCell(rowIndex, columnIndex));
                }
            }
        }

        /// <summary>Links a cell to an external address: a web page, mail address or file.</summary>
        /// <param name="a1">The A1 cell reference.</param>
        /// <param name="uri">An absolute URI or a relative file target.</param>
        /// <param name="options">Cell text, tooltip and styling; null writes the target as styled cell text.</param>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public void AddHyperlink(string a1, Uri uri, ExcelHyperlinkOptions? options = null) =>
        #pragma warning restore RS0026, RS0027
            AddHyperlink(GetRowIndex(a1), GetColumnIndex(a1), uri, options);

        /// <summary>Links a cell to an external address: a web page, mail address or file.</summary>
        /// <param name="row">The 1-based row.</param>
        /// <param name="column">The 1-based column.</param>
        /// <param name="uri">An absolute URI or a relative file target.</param>
        /// <param name="options">Cell text, tooltip and styling; null writes the target as styled cell text.</param>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public void AddHyperlink(int row, int column, Uri uri, ExcelHyperlinkOptions? options = null) {
        #pragma warning restore RS0026, RS0027
            ArgumentNullException.ThrowIfNull(uri);
            options ??= new ExcelHyperlinkOptions();
            string target = uri.OriginalString;
            if (options.KeepCellValue) SetHyperlinkReference(row, column, target, options.Style, options.Tooltip);
            else SetHyperlink(row, column, target, options.Display, options.Style, options.Tooltip);
        }

        /// <summary>Links a cell to a cell on a worksheet of this workbook.</summary>
        /// <param name="a1">The A1 cell reference of the link cell.</param>
        /// <param name="target">The worksheet the link opens.</param>
        /// <param name="targetA1">The cell or range the link selects on <paramref name="target"/>.</param>
        /// <param name="options">Cell text, tooltip and styling; null writes the location as styled cell text.</param>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public void AddHyperlink(string a1, ExcelSheet target, string targetA1, ExcelHyperlinkOptions? options = null) =>
        #pragma warning restore RS0026, RS0027
            AddHyperlink(GetRowIndex(a1), GetColumnIndex(a1), target, targetA1, options);

        /// <summary>Links a cell to a cell on a worksheet of this workbook.</summary>
        /// <param name="row">The 1-based row of the link cell.</param>
        /// <param name="column">The 1-based column of the link cell.</param>
        /// <param name="target">The worksheet the link opens.</param>
        /// <param name="targetA1">The cell or range the link selects on <paramref name="target"/>.</param>
        /// <param name="options">Cell text, tooltip and styling; null writes the location as styled cell text.</param>
        #pragma warning disable RS0026, RS0027 // 4.0 replaces the earlier overloads; optional parameters stay last.
        public void AddHyperlink(int row, int column, ExcelSheet target, string targetA1, ExcelHyperlinkOptions? options = null) {
        #pragma warning restore RS0026, RS0027
            ArgumentNullException.ThrowIfNull(target);
            if (string.IsNullOrWhiteSpace(targetA1)) throw new ArgumentNullException(nameof(targetA1));
            options ??= new ExcelHyperlinkOptions();
            string location = $"'{EscapeSheetNameForLink(target.Name)}'!{targetA1}";
            if (options.KeepCellValue) AddInternalHyperlinkReference(ExcelA1.CellReference(row, column), location, options.Style, tooltip: options.Tooltip);
            else SetInternalLink(row, column, location, options.Display, options.Style, options.Tooltip);
        }

        /// <summary>Removes the hyperlink from a cell. The cell value and style stay.</summary>
        /// <param name="a1">The A1 cell reference.</param>
        /// <returns>True when the cell had a hyperlink.</returns>
        public bool RemoveHyperlink(string a1) => RemoveHyperlink(GetRowIndex(a1), GetColumnIndex(a1));

        /// <summary>Removes the hyperlink from a cell. The cell value and style stay.</summary>
        /// <param name="row">The 1-based row.</param>
        /// <param name="column">The 1-based column.</param>
        /// <returns>True when the cell had a hyperlink.</returns>
        public bool RemoveHyperlink(int row, int column) {
            string reference = ExcelA1.CellReference(row, column);
            bool removed = false;
            WriteLock(() => {
                OfficeXmlNode worksheet = WorksheetMetadataRoot;
                OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(worksheet, "hyperlinks").FirstOrDefault();
                if (hyperlinks.IsNone) return;
                removed = SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink")
                    .Any(link => string.Equals(link.Attribute("ref"), reference, StringComparison.OrdinalIgnoreCase));
                if (!removed) return;
                RemoveHyperlinksByReference(hyperlinks, reference);
                if (!SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink").Any()) hyperlinks.Remove();
            });
            return removed;
        }

        private OfficeXmlNode PrepareHyperlinkContainer(string reference) {
            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(worksheet, "hyperlinks").FirstOrDefault();
            if (hyperlinks.IsNone) {
                return worksheet.InsertBefore(worksheet.CreateElement(WorksheetMarkup, "hyperlinks"),
                    worksheet.Child(WorksheetMarkup, "tableParts"));
            }
            HyperlinkReferences references = GetHyperlinkReferences(hyperlinks);
            if (references.Remove(reference)) {
                RemoveHyperlinksByReference(hyperlinks, reference);
                references.Keep();
            }
            return hyperlinks;
        }

        private void AddHyperlinkMarkup(OfficeXmlNode hyperlinks, string reference, string? tooltip,
            string? relationshipId = null, string? location = null) {
            // The references stay current only while the links added here are the worksheet's only edits.
            HyperlinkReferences? references = _hyperlinkReferences is { } known && known.IsCurrent(hyperlinks) ? known : null;
            OfficeXmlNode hyperlink = hyperlinks.Append(hyperlinks.CreateElement(WorksheetMarkup, "hyperlink"));
            hyperlink.SetAttribute("ref", reference);
            if (relationshipId != null) hyperlink.SetAttribute(OfficeXmlNamespaces.Relationships, "id", relationshipId);
            if (location != null) hyperlink.SetAttribute("location", location);
            hyperlink.SetAttribute("tooltip", string.IsNullOrWhiteSpace(tooltip) ? string.Empty : tooltip);
            if (references != null) {
                references.Add(reference);
                references.Keep();
            }
        }

        // The references of the worksheet's links, kept while the worksheet markup is unchanged but for the links added
        // here. A new link replaces any link of its cell, and finding one read every link, so linking a cell on each of
        // n rows took time in proportion to n squared.
        private HyperlinkReferences? _hyperlinkReferences;

        private HyperlinkReferences GetHyperlinkReferences(OfficeXmlNode hyperlinks) {
            if (_hyperlinkReferences is { } known && known.IsCurrent(hyperlinks)) return known;
            var references = new HyperlinkReferences(hyperlinks);
            foreach (OfficeXmlNode link in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink")) {
                if (link.Attribute("ref") is string linked) references.Add(linked);
            }
            references.Keep();
            _hyperlinkReferences = references;
            return references;
        }

        private sealed class HyperlinkReferences {
            private readonly OfficeXmlNode _hyperlinks;
            private readonly HashSet<string> _references = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            private int _version;

            internal HyperlinkReferences(OfficeXmlNode hyperlinks) => _hyperlinks = hyperlinks;

            /// <summary>Whether these are the references of <paramref name="hyperlinks"/> as its worksheet now stands.</summary>
            internal bool IsCurrent(OfficeXmlNode hyperlinks) => _hyperlinks == hyperlinks && _version == hyperlinks.Tree!.Version;

            internal void Add(string reference) => _references.Add(reference);

            internal bool Remove(string reference) => _references.Remove(reference);

            /// <summary>Records that the references match the worksheet after an edit they were updated for.</summary>
            internal void Keep() => _version = _hyperlinks.Tree!.Version;
        }

        internal static IEnumerable<OfficeXmlNode> SelectedWorksheetMetadataChildren(OfficeXmlNode parent, string name, int depth = 0) {
            foreach (OfficeXmlNode child in parent.Children()) {
                if (child.Is(WorksheetMarkup, name)) {
                    yield return child;
                } else if (depth < 32 && child.Is(OfficeXmlNamespaces.MarkupCompatibility, "AlternateContent")) {
                    foreach (OfficeXmlNode selected in SelectedWorksheetMetadataChildren(GetWorksheetCompatibilityBranch(child), name, depth + 1))
                        yield return selected;
                }
            }
        }

        private void RemoveHyperlinksByReference(OfficeXmlNode hyperlinks, string reference) {
            List<OfficeXmlNode> matches = SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink")
                .Where(link => string.Equals(link.Attribute("ref"), reference, StringComparison.OrdinalIgnoreCase)).ToList();
            if (matches.Count == 0) return;

            var removedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (OfficeXmlNode hyperlink in matches) {
                if (hyperlink.Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } id) removedIds.Add(id);
                hyperlink.Remove();
            }
            if (removedIds.Count == 0) return;

            OfficeXmlNode worksheet = WorksheetMetadataRoot;
            foreach (OfficeXmlNode link in worksheet.Descendants(WorksheetMarkup, "hyperlink")) {
                if (link.Attribute(OfficeXmlNamespaces.Relationships, "id") is string id) removedIds.Remove(id);
            }
            ExcelPartRef part = ExcelPartRef.WorksheetForMetadata(this);
            foreach (var relationship in part.Hyperlinks().Where(relationship => removedIds.Contains(relationship.Id)).ToList()) {
                if (!HasWorksheetRelationshipReference(worksheet, relationship.Id)) part.RemoveHyperlink(relationship.Id);
            }
        }

        private void RemoveRangeMoveDestinationHyperlinks(
            ExcelReference source,
            int destinationFirstRow,
            int destinationFirstColumn,
            int destinationLastRow,
            int destinationLastColumn) {
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "hyperlinks").FirstOrDefault();
            if (hyperlinks.IsNone) return;
            ExcelReference destination = ExcelReference.Parse(
                ExcelA1.CellReference(destinationFirstRow, destinationFirstColumn) + ":" +
                ExcelA1.CellReference(destinationLastRow, destinationLastColumn));
            foreach (OfficeXmlNode hyperlink in SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink").ToList()) {
                if (hyperlink.Attribute("ref") is not string referenceText
                    || !ExcelReference.TryParse(referenceText, out ExcelReference? reference)
                    || !reference!.Intersects(destination)
                    || reference.Intersects(source)) continue;
                RemoveHyperlinksByReference(hyperlinks, referenceText);
            }
            if (hyperlinks.FirstChild.IsNone && !hyperlinks.HasAttributes && !ExcelDocument.HasMiscellaneousPartChildren(hyperlinks)) hyperlinks.Remove();
        }

        private void ValidateRangeMoveHyperlinks(
            ExcelReference source,
            ExcelReference destination,
            MutationPlanScanBudget? budget) {
            OfficeXmlNode hyperlinks = SelectedWorksheetMetadataChildren(WorksheetMetadataRoot, "hyperlinks").FirstOrDefault();
            if (hyperlinks.IsNone) return;
            foreach (OfficeXmlNode hyperlink in InspectMutationPlanElements(SelectedWorksheetMetadataChildren(hyperlinks, "hyperlink"), budget)) {
                if (hyperlink.Attribute("ref") is not string referenceText
                    || !ExcelReference.TryParse(referenceText, out ExcelReference? reference)) continue;
                bool intersectsSource = reference!.Intersects(source);
                bool containedInSource = ReferenceIsContainedBy(reference, source);
                if (intersectsSource && !containedInSource) {
                    throw new InvalidOperationException(
                        $"Range move cannot preserve partially overlapping hyperlink '{referenceText}'. Move the complete hyperlink range first.");
                }
                if (!intersectsSource
                    && reference.Intersects(destination)
                    && !ReferenceIsContainedBy(reference, destination)) {
                    throw new InvalidOperationException(
                        $"Range move cannot partially overwrite hyperlink '{referenceText}'. Move to a destination that contains the complete hyperlink range.");
                }
            }
        }

        private static bool ReferenceIsContainedBy(ExcelReference reference, ExcelReference boundary) {
            reference.GetBounds(out int r1, out int c1, out int r2, out int c2);
            return boundary.Contains(r1, c1) && boundary.Contains(r2, c2);
        }
    }
}
