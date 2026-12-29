using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {



        /// <summary>
        /// Returns the worksheet with this name, or adds it when the workbook has none.
        /// </summary>
        /// <param name="name">Requested worksheet name. Under <see cref="ExcelSheetNameValidationMode.Sanitize"/> an existing
        /// sheet also matches the name <see cref="AddSheet(string, ExcelSheetNameValidationMode)"/> would give it.</param>
        /// <param name="validationMode">How to validate the name of an added worksheet.</param>
        /// <returns>The existing or added worksheet.</returns>
        public ExcelSheet GetOrAddSheet(string name, ExcelSheetNameValidationMode validationMode = ExcelSheetNameValidationMode.Sanitize) {
            ArgumentException.ThrowIfNullOrWhiteSpace(name);
            IReadOnlyList<ExcelSheet> sheets = Sheets;
            ExcelSheet? existing = validationMode == ExcelSheetNameValidationMode.Sanitize
                ? SheetNameLookup.FindByRequestedName(sheets, name)
                : sheets.FirstOrDefault(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));
            return existing ?? AddSheet(name, validationMode);
        }

        /// <summary>
        /// Adds a worksheet to the document.
        /// </summary>
        /// <param name="name">Worksheet name.</param>
        /// <returns>Created <see cref="ExcelSheet"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
#pragma warning disable RS0026, RS0027 // Existing overload family; only the parameter name changed for 4.0.
        public ExcelSheet AddSheet(string name = "") {
#pragma warning restore RS0026, RS0027
            return AddSheet(name, ExcelSheetNameValidationMode.Sanitize);
        }

        /// <summary>
        /// Adds a worksheet to the document with control over name validation.
        /// </summary>
        /// <param name="name">Requested worksheet name.</param>
        /// <param name="validationMode">How to validate the sheet name: None (no checks), Sanitize (coerce), or Strict (throw on invalid).</param>
        /// <returns>Created <see cref="ExcelSheet"/> instance.</returns>
        [PowerForge.Fluent.FluentScope]
        public ExcelSheet AddSheet(string name, ExcelSheetNameValidationMode validationMode) =>
            AddSheet(name, validationMode, CancellationToken.None);

        /// <summary>
        /// Adds a worksheet, observing cancellation while earlier deferred worksheet data is materialized.
        /// </summary>
        /// <param name="name">Requested worksheet name.</param>
        /// <param name="validationMode">How to validate the worksheet name.</param>
        /// <param name="cancellationToken">Cancels deferred materialization and worksheet creation.</param>
        /// <returns>The created worksheet.</returns>
        /// <exception cref="OperationCanceledException">The operation was canceled.</exception>
        public ExcelSheet AddSheet(string name, ExcelSheetNameValidationMode validationMode, CancellationToken cancellationToken) {
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelDocument));
            cancellationToken.ThrowIfCancellationRequested();
            if (!_materializingDeferredDataSetImport && HasUnmaterializedDirectDataSetRows) {
                MaterializeDeferredDataSetImportKeepingCellBuffers(cancellationToken);
            }

            return Locking.ExecuteWrite(EnsureLock(), () => {
                cancellationToken.ThrowIfCancellationRequested();
                EnsureSheetCacheInitialized(_lock);
                if (_deferredWorkbook != null) {
                    string deferredName = ValidateOrSanitizeSheetName(name, validationMode, currentSheetName: null);
                    return AddDeferredSheet(deferredName);
                }
                if (!SheetCacheMatchesWorkbook()) {
                    // Sheets were added or removed without going through the cache; refresh it and the sheet ids.
                    MarkSheetCacheDirty();
                    EnsureSheetCacheInitialized(_lock);
                }
                string sheetName = ValidateOrSanitizeSheetName(name, validationMode, currentSheetName: null);
                ExcelSheet excelSheet = new ExcelSheet(this, ExcelPartRef.Workbook(this), sheetName);
                AppendNewSheetToCache(excelSheet);
                MarkRequiresSavePreflight();
                return excelSheet;
            });
        }

        /// <summary>
        /// Adds a worksheet under the name its source file gives it. Formulas refer to that name, so one Excel accepts keeps
        /// its outer spaces and repeated underscores; any other name goes through <paramref name="fallback"/>.
        /// </summary>
        internal ExcelSheet AddImportedSheet(string name, ExcelSheetNameValidationMode fallback) =>
            AddSheet(name, IsUsableSourceSheetName(name) && !SheetNameExists(name) ? ExcelSheetNameValidationMode.None : fallback);

        private static string ImportedWorksheetName(string name, ISet<string> existing) =>
            IsUsableSourceSheetName(name) && !existing.Contains(name) ? name : SanitizeWorksheetName(name, existing);

        private static bool IsUsableSourceSheetName(string name) =>
            !string.IsNullOrWhiteSpace(name)
            && name.Length <= 31
            && name[0] != '\''
            && name[name.Length - 1] != '\''
            && name.IndexOfAny(new[] { ':', '\\', '/', '?', '*', '[', ']' }) < 0
            && !name.Any(char.IsControl)
            && ExcelTextValidation.FindUnpairedSurrogate(name) == null;

        private bool SheetNameExists(string name) =>
            Sheets.Any(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase));

        internal ExcelSheet? GetOrCreateDeferredDirectTabularSheet(string worksheetName) {
            ArgumentException.ThrowIfNullOrEmpty(worksheetName);

            return Locking.ExecuteWrite(EnsureLock(), () => {
                List<ExcelSheet> sheets = GetSheetsForLockedOperation();
                if (sheets.Count != 0) {
                    return sheets.Count == 1
                        && string.Equals(sheets[0].Name, worksheetName, StringComparison.Ordinal)
                        ? sheets[0]
                        : null;
                }

                if (!HasDeferredDirectDataSetImport) {
                    return null;
                }

                EnsureSheetCacheInitialized(_lock);
                var sheet = new ExcelSheet(this, ExcelPartRef.Workbook(this), worksheetName);
                _sheetCacheDirty = true;
                _cachedSheets = null;
                return sheet;
            });
        }

        internal void RenameWorksheet(ExcelSheet sheet, string worksheetName, ExcelSheetNameValidationMode validationMode) {
            ArgumentNullException.ThrowIfNull(sheet);

            Locking.ExecuteWrite(EnsureLock(), () => {
                string currentName = sheet.Name;
                string validatedName = ValidateOrSanitizeSheetName(worksheetName, validationMode, currentName);
                if (string.Equals(currentName, validatedName, StringComparison.Ordinal)) {
                    return;
                }

                const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
                ExcelPartRef workbook = ExcelPartRef.Workbook(this);
                OfficeXmlNode sheets = workbook.Root.Child(spreadsheet, "sheets");
                OfficeXmlNode target = default;
                ExcelPartRef currentPart = ExcelPartRef.WorksheetForMetadata(sheet);
                foreach (OfficeXmlNode entry in sheets.Children(spreadsheet, "sheet")) {
                    if (currentPart.IsNone || workbook.GetPartById(entry.Attribute(OfficeXmlNamespaces.Relationships, "id")) != currentPart) continue;
                    target = entry;
                    break;
                }
                if (target.IsNone) throw new ArgumentException("Worksheet not found in workbook.", nameof(sheet));

                DisqualifyDirectDataSetFastSaveState();
                target.SetAttribute("name", validatedName);
                UpdateSheetNameReferences(currentName, validatedName);
                SourceLayout?.Rename(currentName, validatedName);
                RenameFormulasWithoutResult(currentName, validatedName);
                workbook.SaveRoot();
                MarkRequiresSavePreflight();
            });
        }

        internal static string PrepareStrictWorksheetName(string? name, ISet<string> existing) {
            string prepared = (name ?? string.Empty).Trim().Trim('\'', ' ');
            if (string.IsNullOrEmpty(prepared)) throw new ArgumentException("Worksheet name cannot be empty.", nameof(name));
            if (prepared.Length > 31) throw new ArgumentException("Worksheet name cannot exceed 31 characters.", nameof(name));
            foreach (char character in prepared) {
                if (character is ':' or '\\' or '/' or '?' or '*' or '[' or ']')
                    throw new ArgumentException("Worksheet name contains invalid characters (: \\ / ? * [ ]).", nameof(name));
            }
            ExcelTextValidation.ThrowIfUnpairedSurrogate(prepared, nameof(name), "Worksheet name");
            if (existing.Contains(prepared)) throw new ArgumentException($"Worksheet name '{prepared}' already exists.", nameof(name));
            return prepared;
        }

        private string ValidateOrSanitizeSheetName(string name, ExcelSheetNameValidationMode mode, string? currentSheetName) {
            // Collect existing names (case-insensitive)
            var existing = new System.Collections.Generic.HashSet<string>(System.StringComparer.OrdinalIgnoreCase);
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            IEnumerable<string?> names = _deferredWorkbook != null ? DeferredSheetNames()
                : ExcelPartRef.Workbook(this).Root.Child(spreadsheet, "sheets").Children(spreadsheet, "sheet").ToList()
                    .Select(entry => entry.Attribute("name"));
            foreach (string? existingName in names) {
                if (string.IsNullOrEmpty(existingName)) continue;
                if (!string.IsNullOrEmpty(currentSheetName) && string.Equals(existingName, currentSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                existing.Add(existingName!);
            }

            if (mode == ExcelSheetNameValidationMode.None) {
                // Preserve historical behavior: default to "Sheet1" when empty
                if (string.IsNullOrEmpty(name)) name = "Sheet1";
                return name;
            }

            if (mode == ExcelSheetNameValidationMode.Strict) {
                return PrepareStrictWorksheetName(name, existing);
            }

            return SanitizeWorksheetName(name, existing);
        }

        private static string SanitizeWorksheetName(string name, ISet<string> existing) {
            string baseName = (name ?? string.Empty).Trim().Trim('\'', ' ');
            var sb = new System.Text.StringBuilder(baseName.Length > 0 ? baseName.Length : 5);
            // Invalid characters and unpaired surrogates become underscores, and runs of underscores collapse to one for nicer names.
            for (int index = 0; index < baseName.Length; index++) {
                char c = baseName[index];
                bool pairedSurrogate = char.IsHighSurrogate(c) && index + 1 < baseName.Length && char.IsLowSurrogate(baseName[index + 1]);
                if (pairedSurrogate) {
                    sb.Append(c).Append(baseName[++index]);
                    continue;
                }
                char next = c == ':' || c == '\\' || c == '/' || c == '?' || c == '*' || c == '[' || c == ']' || char.IsSurrogate(c) ? '_' : c;
                if (next == '_' && sb.Length > 0 && sb[sb.Length - 1] == '_') continue;
                sb.Append(next);
            }
            // Replacements and truncation can expose an edge apostrophe, which Excel rejects in a worksheet name.
            string cleaned = TrimSanitizedSheetNameEdges(sb.ToString());
            if (cleaned.Length > 31) cleaned = TrimSanitizedSheetNameEdges(ExcelSheetNameText.Truncate(cleaned, 31));
            if (cleaned.Length == 0) cleaned = GenerateDefaultSheetName(existing);

            // Ensure uniqueness by appending (2), (3), ...
            string candidate = cleaned;
            int n = 2;
            while (existing.Contains(candidate)) {
                string suffix = " (" + n.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")";
                int maxBase = 31 - suffix.Length;
                string basePart = cleaned.Length > maxBase ? ExcelSheetNameText.Truncate(cleaned, maxBase) : cleaned;
                candidate = basePart + suffix;
                n++;
            }
            return candidate;
        }

        private static string TrimSanitizedSheetNameEdges(string name) {
            static bool IsEdge(char character) => char.IsWhiteSpace(character) || character == '_' || character == '\'';
            int start = 0, end = name.Length;
            while (start < end && IsEdge(name[start])) start++;
            while (end > start && IsEdge(name[end - 1])) end--;
            return name.Substring(start, end - start);
        }

        private static string GenerateDefaultSheetName(System.Collections.Generic.ISet<string> existing) {
            int n = 1;
            string candidate = "Sheet1";
            while (existing.Contains(candidate)) {
                n++;
                candidate = "Sheet" + n.ToString(System.Globalization.CultureInfo.InvariantCulture);
            }

            return candidate;
        }
    }
}
