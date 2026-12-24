namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Applies reusable header-based column number formats to the worksheet.
        /// </summary>
        /// <param name="plan">Column format plan to apply.</param>
        /// <param name="includeHeaderRow">True to include header cells in every rule unless a rule already includes them.</param>
        /// <param name="autoFit">True to auto-fit every resolved formatted column.</param>
        /// <param name="headerRow">Optional one-based row containing the headers used to resolve column names.</param>
        /// <param name="options">Read options used while resolving headers.</param>
        /// <returns>One result per configured rule.</returns>
        public IReadOnlyList<ExcelColumnFormatResult> ApplyColumnFormatPlan(
            ExcelColumnFormatPlan plan,
            bool includeHeaderRow = false,
            bool autoFit = false,
            int? headerRow = null,
            ExcelReaderOptions? options = null) {
            ArgumentNullException.ThrowIfNull(plan);
            if (headerRow.HasValue && headerRow.Value <= 0) throw new ArgumentOutOfRangeException(nameof(headerRow), "Header row must be 1 or greater.");

            var results = new List<ExcelColumnFormatResult>(plan.Rules.Count);
            Dictionary<string, int>? explicitHeaders = null;
            foreach (ExcelColumnFormatRule rule in plan.Rules) {
                string numberFormat = rule.ResolveNumberFormat();
                bool ruleIncludeHeader = includeHeaderRow || rule.IncludeHeaderRow;
                if (!TryResolveColumnFormatRule(rule, ruleIncludeHeader, headerRow, options, ref explicitHeaders, out int columnIndex, out bool directCandidateMatched, out bool directCandidateAvailable)) {
                    results.Add(new ExcelColumnFormatResult(
                        rule.Header,
                        columnIndex: null,
                        applied: false,
                        numberFormat,
                        warning: $"Header '{rule.Header}' was not found on worksheet '{Name}'."));
                    continue;
                }

                if (directCandidateMatched && !ruleIncludeHeader) {
                    bool updateMaterializedWorksheet = Document.HasMaterializedDirectTabularFastSaveWorksheet(this);
                    if (Document.TrySetDirectTabularSaveCandidateColumnNumberFormat(this, columnIndex, numberFormat)) {
                        if (updateMaterializedWorksheet) {
                            ApplyColumnNumberFormat(columnIndex, headerRow, ruleIncludeHeader, numberFormat);
                        }
                    } else {
                        ApplyColumnNumberFormat(columnIndex, headerRow, ruleIncludeHeader, numberFormat);
                    }
                } else if (directCandidateMatched) {
                    ColumnStyleByHeader(rule.Header, ruleIncludeHeader, options).SetNumberFormat(numberFormat);
                } else {
                    ApplyColumnNumberFormat(columnIndex, headerRow, ruleIncludeHeader, numberFormat);
                }

                if (autoFit || rule.AutoFit) {
                    AutoFitColumn(columnIndex);
                }

                results.Add(new ExcelColumnFormatResult(
                    rule.Header,
                    columnIndex,
                    applied: true,
                    numberFormat,
                    warning: null));
            }

            return results;
        }

        private bool TryResolveColumnFormatRule(
            ExcelColumnFormatRule rule,
            bool includeHeaderRow,
            int? headerRow,
            ExcelReaderOptions? options,
            ref Dictionary<string, int>? explicitHeaders,
            out int columnIndex,
            out bool directCandidateMatched,
            out bool directCandidateAvailable) {
            columnIndex = 0;
            directCandidateMatched = false;
            directCandidateAvailable = false;

            bool allowDirectCandidateLookup = !headerRow.HasValue || headerRow.Value == 1;
            if (allowDirectCandidateLookup
                && Document.TryGetDirectTabularSaveCandidateColumnByHeader(this, rule.Header, includeHeaderRow, options, out columnIndex, out _, out _, out directCandidateAvailable)) {
                directCandidateMatched = true;
                return true;
            }

            if (allowDirectCandidateLookup && directCandidateAvailable && columnIndex > 0) {
                directCandidateMatched = true;
                return true;
            }

            if (!headerRow.HasValue) return TryGetColumnIndexByHeader(rule.Header, out columnIndex, options);

            if (string.IsNullOrWhiteSpace(rule.Header)) return false;
            ExcelReaderOptions readOptions = options ?? DefaultHeaderReadOptions;
            explicitHeaders ??= ReadHeaderRow(headerRow.Value, readOptions);
            return explicitHeaders.TryGetValue(ExcelHeaderNameHelper.NormalizeHeader(rule.Header, readOptions.NormalizeHeaders), out columnIndex);
        }

        /// <summary>Column names of any row, formatted from the typed cell values like the names of the first row.</summary>
        private Dictionary<string, int> ReadHeaderRow(int headerRow, ExcelReaderOptions options) {
            var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var (_, firstColumn, _, lastColumn) = ExcelA1.ParseRange(GetUsedRangeA1());
            int columnCount = lastColumn - firstColumn + 1;
            if (columnCount <= 0 || headerRow > ExcelA1.MaxRows) return columns;

            using var reader = _excelDocument.CreateReader(options);
            object?[,] values = reader.GetSheet(Name).ReadRange(
                ExcelA1.CellReference(headerRow, firstColumn) + ":" + ExcelA1.CellReference(headerRow, lastColumn));
            if (values.GetLength(0) == 0) return columns;

            var names = new string?[columnCount];
            for (int offset = 0; offset < columnCount; offset++) names[offset] = ExcelCellValueText.FormatHeader(values[0, offset], options.Culture);
            AddHeaderNames(columns, names, firstColumn, options.NormalizeHeaders);

            // The stored text also names a column, such as 1 for a TRUE header, unless it is the name of another column.
            for (int offset = 0; offset < columnCount; offset++) names[offset] = TryGetCellText(headerRow, firstColumn + offset, out string text) ? text : null;
            AddHeaderNames(columns, names, firstColumn, options.NormalizeHeaders);
            return columns;
        }

        private static void AddHeaderNames(Dictionary<string, int> columns, string?[] names, int firstColumn, bool normalizeHeaders) {
            string[] headers = ExcelHeaderNameHelper.BuildUniqueHeaders(names.Length, offset => names[offset], normalizeHeaders);
            for (int offset = 0; offset < names.Length; offset++) {
                // An empty cell has only a generated name, which no rule can mean.
                if (!string.IsNullOrWhiteSpace(names[offset]) && !columns.ContainsKey(headers[offset])) columns.Add(headers[offset], firstColumn + offset);
            }
        }

        private void ApplyColumnNumberFormat(int columnIndex, int? headerRow, bool includeHeaderRow, string numberFormat) {
            string usedRange = GetUsedRangeA1();
            var (usedStartRow, _, usedEndRow, _) = ExcelA1.ParseRange(usedRange);
            int startRow = headerRow.HasValue
                ? (includeHeaderRow ? headerRow.Value : headerRow.Value + 1)
                : (includeHeaderRow ? usedStartRow : usedStartRow + 1);
            if (startRow > usedEndRow) {
                return;
            }

            string column = ExcelA1.ColumnIndexToLetters(columnIndex);
            FormatRange(
                column + startRow.ToString(System.Globalization.CultureInfo.InvariantCulture) + ":" +
                column + usedEndRow.ToString(System.Globalization.CultureInfo.InvariantCulture),
                numberFormat);
        }
    }
}
