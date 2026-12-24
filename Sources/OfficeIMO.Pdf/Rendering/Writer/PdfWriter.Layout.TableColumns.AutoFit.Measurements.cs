namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private readonly struct AutoFitColumnProfile {
        public AutoFitColumnProfile(bool containsStructuredKeyValuePathText, bool containsQualifiedIdentifierText, bool containsDottedQualifiedIdentifierText, bool containsUppercaseDelimitedCodeText) {
            ContainsStructuredKeyValuePathText = containsStructuredKeyValuePathText;
            ContainsQualifiedIdentifierText = containsQualifiedIdentifierText;
            ContainsDottedQualifiedIdentifierText = containsDottedQualifiedIdentifierText;
            ContainsUppercaseDelimitedCodeText = containsUppercaseDelimitedCodeText;
        }

        public bool ContainsStructuredKeyValuePathText { get; }
        public bool ContainsQualifiedIdentifierText { get; }
        public bool ContainsDottedQualifiedIdentifierText { get; }
        public bool ContainsUppercaseDelimitedCodeText { get; }
    }

    // Longest inline code token, in ems of the row font, that sets a column minimum on its own.
    private const double AutoFitMaximumCodeTokenEms = 20D;
    private const int AutoFitWholeCodeRunCharacters = 16;
    private static readonly char[] AutoFitCodeRunSplitChars = { ' ', '\n', '\t' };

    // A short code value stays on one line; longer code wraps only at its spaces.
    private static IEnumerable<string> GetAutoFitCodeRunTokens(string text) {
        string trimmed = (text ?? string.Empty).Trim();
        if (trimmed.Length == 0) yield break;
        if (trimmed.Length <= AutoFitWholeCodeRunCharacters && trimmed.IndexOf('\n') < 0) {
            yield return trimmed;
            yield break;
        }

        foreach (string token in trimmed.Split(AutoFitCodeRunSplitChars, StringSplitOptions.RemoveEmptyEntries)) {
            yield return token;
        }
    }

    private sealed class AutoFitTableMeasurements {
        internal AutoFitTableMeasurements(
            AutoFitColumnProfile[] profiles,
            double[] preferredWidths,
            double[] minimumWidths,
            double[] paddingWidths, double[]? sourcePreferredWidths = null, double[]? physicalMinimumWidths = null) {
            Profiles = profiles;
            PreferredWidths = preferredWidths;
            MinimumWidths = minimumWidths;
            PaddingWidths = paddingWidths;
            SourcePreferredWidths = sourcePreferredWidths;
            PhysicalMinimumWidths = physicalMinimumWidths;
        }

        internal AutoFitColumnProfile[] Profiles { get; }

        internal double[] PreferredWidths { get; }

        internal double[] MinimumWidths { get; }

        internal double[] PaddingWidths { get; }

        internal double[]? SourcePreferredWidths { get; }

        internal double[]? PhysicalMinimumWidths { get; }
    }

    private readonly struct AutoFitTextProfile {
        internal AutoFitTextProfile(string text) {
            IsGuidLike = IsGuidLikeAutoFitText(text);
            IsSingleLetterNumericDelimitedCode = IsSingleLetterNumericDelimitedCodeAutoFitText(text);
            IsSingleLetterNumericDelimitedCodeList = IsSingleLetterNumericDelimitedCodeListAutoFitText(text);
            IsUppercaseDelimitedCode = IsUppercaseDelimitedCodeAutoFitText(text);
            IsCompactDateTime = IsCompactDateTimeAutoFitText(text);
            IsShortSingleSlashQualified = IsShortSingleSlashQualifiedAutoFitText(text);
            IsShortCamelCase = IsShortCamelCaseAutoFitText(text);
            IsStructuredPath = IsStructuredPathAutoFitText(text);
            IsQualifiedIdentifier = IsQualifiedIdentifierAutoFitText(text);
            IsDottedQualified = IsDottedQualifiedAutoFitText(text);
            HasTechnicalBreakCharacters = HasTechnicalAutoFitBreakCharacters(text);
            HasCamelCaseBreak = HasCamelCaseAutoFitBreak(text);
            HasWhitespaceBreak = HasWhitespaceAutoFitBreak(text);
        }

        internal bool IsGuidLike { get; }
        internal bool IsSingleLetterNumericDelimitedCode { get; }
        internal bool IsSingleLetterNumericDelimitedCodeList { get; }
        internal bool IsUppercaseDelimitedCode { get; }
        internal bool IsCompactDateTime { get; }
        internal bool IsShortSingleSlashQualified { get; }
        internal bool IsShortCamelCase { get; }
        internal bool IsStructuredPath { get; }
        internal bool IsQualifiedIdentifier { get; }
        internal bool IsDottedQualified { get; }
        internal bool HasTechnicalBreakCharacters { get; }
        internal bool HasCamelCaseBreak { get; }
        internal bool HasWhitespaceBreak { get; }
    }

    private static OfficeIMO.Drawing.OfficeFontInfo ToOfficeFontInfo(PdfStandardFont font, double size) {
        string family = font switch {
            PdfStandardFont.TimesRoman or PdfStandardFont.TimesBold or PdfStandardFont.TimesItalic or PdfStandardFont.TimesBoldItalic => "Times New Roman",
            PdfStandardFont.Courier or PdfStandardFont.CourierBold or PdfStandardFont.CourierOblique or PdfStandardFont.CourierBoldOblique => "Courier New",
            _ => "Helvetica"
        };

        OfficeIMO.Drawing.OfficeFontStyle style = OfficeIMO.Drawing.OfficeFontStyle.Regular;
        switch (font) {
            case PdfStandardFont.HelveticaBold:
            case PdfStandardFont.HelveticaBoldOblique:
            case PdfStandardFont.TimesBold:
            case PdfStandardFont.TimesBoldItalic:
            case PdfStandardFont.CourierBold:
            case PdfStandardFont.CourierBoldOblique:
                style |= OfficeIMO.Drawing.OfficeFontStyle.Bold;
                break;
        }

        switch (font) {
            case PdfStandardFont.HelveticaOblique:
            case PdfStandardFont.HelveticaBoldOblique:
            case PdfStandardFont.TimesItalic:
            case PdfStandardFont.TimesBoldItalic:
            case PdfStandardFont.CourierOblique:
            case PdfStandardFont.CourierBoldOblique:
                style |= OfficeIMO.Drawing.OfficeFontStyle.Italic;
                break;
        }

        return new OfficeIMO.Drawing.OfficeFontInfo(family, size, style);
    }

    private static AutoFitTableMeasurements MeasureAutoFitTableColumns(TableBlock table, PdfCreateOptions options, PdfTableStyle style, double fontSize, int headerRowCount, int footerStartRowIndex) {
        int cols = GetTableColumnCount(table);
        var containsStructuredKeyValuePathText = new bool[cols];
        var containsQualifiedIdentifierText = new bool[cols];
        var containsDottedQualifiedIdentifierText = new bool[cols];
        var containsUppercaseDelimitedCodeText = new bool[cols];
        bool containsAnyStructuredKeyValuePathText = false;
        bool containsAnyCamelCaseText = false;
        bool containsAnyUppercaseDelimitedCodeText = false;
        bool containsAnyDottedQualifiedText = false;
        bool trackDenseUppercaseDelimitedCodeText = table.Rows.Count >= 100 && cols >= 6;
        int bodyStartRowIndex = Math.Max(0, headerRowCount);
        bool profileAllRows = bodyStartRowIndex >= table.Rows.Count;
        var textProfiles = new AutoFitTextProfile[table.Rows.Count * cols];

        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            bool includeInColumnProfiles = profileAllRows || rowIndex >= bodyStartRowIndex;
            var cells = GetTableCellLayouts(table, rowIndex, cols);
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                TableCellLayout cell = cells[cellIndex];
                string text = cell.Text;
                var textProfile = new AutoFitTextProfile(text);
                textProfiles[rowIndex * cols + cell.Column] = textProfile;

                containsAnyStructuredKeyValuePathText |= textProfile.IsStructuredPath;
                containsAnyDottedQualifiedText |= textProfile.IsDottedQualified;
                containsAnyUppercaseDelimitedCodeText |= textProfile.IsUppercaseDelimitedCode;
                containsAnyCamelCaseText |= textProfile.HasCamelCaseBreak && !textProfile.HasTechnicalBreakCharacters;

                if (!includeInColumnProfiles) {
                    continue;
                }

                for (int column = cell.Column; column < cell.Column + cell.ColumnSpan && column < cols; column++) {
                    containsStructuredKeyValuePathText[column] |= textProfile.IsStructuredPath;
                    containsQualifiedIdentifierText[column] |= textProfile.IsQualifiedIdentifier;
                    containsDottedQualifiedIdentifierText[column] |= textProfile.IsDottedQualified;
                    containsUppercaseDelimitedCodeText[column] |= trackDenseUppercaseDelimitedCodeText && textProfile.IsUppercaseDelimitedCode;
                }
            }
        }

        var profiles = new AutoFitColumnProfile[cols];
        for (int column = 0; column < cols; column++) {
            profiles[column] = new AutoFitColumnProfile(
                containsStructuredKeyValuePathText[column],
                containsQualifiedIdentifierText[column],
                containsDottedQualifiedIdentifierText[column],
                containsUppercaseDelimitedCodeText[column]);
        }

        var preferredWidths = new double[cols];
        var minimumWidths = new double[cols];
        var paddingWidths = new double[cols];
        bool captureConstrainedPreferences = style.PreserveAuthoredPreferencesAtWidthLimit &&
            style.AutoFitWidthUsesContentMinimum && style.MaxWidth.HasValue &&
            style.AutoFitColumnPreferredWidthPoints is { } sourceColumns && sourceColumns.Count == cols &&
            sourceColumns.All(value => value.HasValue) &&
            style.AutoFitCellPreferredWidthPoints?.Count > 0 && style.ImportedColumnWidthFractions == null;
        var sourcePreferredWidths = captureConstrainedPreferences ? new double[cols] : null;
        var physicalMinimumWidths = captureConstrainedPreferences ? new double[cols] : null;
        var physicalSpanMinimums = captureConstrainedPreferences
            ? new System.Collections.Generic.List<(int Column, int Span, double Width)>() : null;
        var precedingAbsolutePreferences = new bool[cols];
        var trailingAutomaticPreferences = new double[cols];
        bool automaticImportedPreferences = style.AutoFitUnspecifiedWidthToContent &&
            style.AutoFitColumnPreferredWidthPoints != null;
        var importedSpanMinimums = new System.Collections.Generic.List<(int Column, int Span, double Width, double PreferredWidth, bool HasAbsolutePreference)>();
        if (style.AutoFitWidthUsesContentMinimum) {
            for (int column = 0; column < cols; column++)
                minimumWidths[column] = GetOptionalColumnWidth(style.ColumnMinWidths?.ConvertAll(static length => length?.ToPoints()), column,
                    "Table minimum column widths must be positive finite values.") ?? 0D;
        }
        if (physicalMinimumWidths != null)
            Array.Copy(minimumWidths, physicalMinimumWidths, cols);
        var normalFont = ToOfficeFontInfo(ChooseNormal(options.DefaultFont), fontSize);
        var measurer = OfficeIMO.Drawing.OfficeTextMeasurer.Create(normalFont);
        bool useLargeDenseTechnicalTable = table.Rows.Count >= 100 && cols >= 6;
        double defaultMaximumTokenWidth = Math.Max(1D, fontSize * Math.Max(4D, 13D - cols));
        bool useLargeDenseCamelCaseCap = table.Rows.Count >= 100 && containsAnyCamelCaseText;
        bool useLargeDenseDelimitedCodeCap = useLargeDenseTechnicalTable &&
            containsAnyUppercaseDelimitedCodeText &&
            containsAnyDottedQualifiedText;
        double denseMaximumTokenWidth = Math.Max(1D, fontSize * (useLargeDenseDelimitedCodeCap ? 2.45D : useLargeDenseCamelCaseCap ? 3.0D : useLargeDenseTechnicalTable ? 2.45D : 3.2D));
        bool useDenseMinimumTokenWidth = cols >= 6 && !containsAnyStructuredKeyValuePathText;

        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++) {
            double rowSize = GetTableRowFontSize(style, rowIndex, headerRowCount, footerStartRowIndex, fontSize);
            PdfStandardFont rowStandardFont = GetTableRowFont(options, GetTableRowBold(style, rowIndex, headerRowCount, footerStartRowIndex));
            var measurementStyle = measurer.CreateStyle(ToOfficeFontInfo(rowStandardFont, rowSize));
            Func<string, double> measureRowFont = value => EstimateSimpleTextWidthForOptions(value, rowStandardFont, rowSize, options);
            var cells = GetTableCellLayouts(table, rowIndex, cols);
            for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++) {
                TableCellLayout cell = cells[cellIndex];
                if (cell.IsGridFiller) continue;
                // The imported measurements below read one wide layout of this cell; build it once.
                TableCellTextLayout? noWrapLayout = null;
                // Imported percentage preferences measure text in source
                // twips before applying the layout's floating-point tolerance.
                // Pictures and controls have independent geometry conversions.
                bool useSourceTextWidthUnits = style.AutoFitWidthUsesContentMinimum &&
                    style.ImportedColumnWidthFractions != null && cell.TextRotation == 0 &&
                    cell.Images.Count == 0 && cell.CheckBoxes.Count == 0 && cell.FormFields.Count == 0 &&
                    !cell.Runs.Any(run => run.InlineElement != null && run.InlineElement is not PdfInlineBox { IsTextSpacer: true });
                AutoFitTextProfile textProfile = textProfiles[rowIndex * cols + cell.Column];
                bool splitMinimumCamelCase = useLargeDenseCamelCaseCap || useLargeDenseDelimitedCodeCap;
                List<string> tokens = GetAutoFitMinimumWidthTokens(cell.Text, splitCamelCase: splitMinimumCamelCase);
                // The preferred width splits camel case; without a camel-case break the minimum tokens are the same split.
                List<string>? preferredSegments = splitMinimumCamelCase || !HasAutoFitCamelCaseBoundary(cell.Text) ? tokens : null;
                double orientedTextWidth = cell.TextRotation != 0
                    ? MeasureOrientedTableTextWidth(cell, rowStandardFont, rowSize, GetTableLeading(style, rowSize), options) : 0D;
                double measuredTextWidth = cell.TextRotation != 0 ? orientedTextWidth : style.AutoFitWidthUsesContentMinimum
                    ? MeasureImportedTableTextWidth(cell, rowStandardFont, rowSize, options, wholeLine: true,
                        noWrapLayout: noWrapLayout ??= CreateImportedTableNoWrapLayout(cell, rowStandardFont, rowSize, options))
                    : cols == 1
                    ? measurer.MeasureWidth(cell.Text, measurementStyle) * 72D / measurementStyle.Dpi
                    : MeasureAutoFitPreferredTextWidth(
                        cell.Text,
                        textProfile,
                        value => measurer.MeasureWidth(value, measurementStyle) * 72D / measurementStyle.Dpi,
                        preferredSegments);
                if (automaticImportedPreferences) measuredTextWidth = Math.Min(measuredTextWidth, MaximumImportedLineWidth);
                double measuredPoints = System.Math.Max(
                    measuredTextWidth,
                    MeasureTableCellObjectWidth(cell));
                double horizontalPadding = GetTableCellPaddingLeft(style, rowIndex, cell.Column) + GetTableCellPaddingRight(style, rowIndex, cell.Column);
                if (style.AutoFitWidthUsesContentMinimum && style.ImportedColumnWidthFractions != null && style.CellSpacing.ToPoints() == 0D &&
                    style.CellBorders != null && style.CellBorders.TryGetValue((rowIndex, cell.Column), out PdfCellBorder? border) &&
                    border.PaintInsideFrame) {
                    // Imported zero-spacing borders shift the text origin by
                    // half their paint while intrinsic widths reserve it all.
                    horizontalPadding += IntrinsicBorderHalfWidth(border.Left, border.LeftBorderSnapshot, border) +
                        IntrinsicBorderHalfWidth(border.Right, border.RightBorderSnapshot, border);
                }
                for (int c = cell.Column; c < cell.Column + cell.ColumnSpan && c < cols; c++)
                    paddingWidths[c] = Math.Max(paddingWidths[c], horizontalPadding / cell.ColumnSpan);
                double requestedWidth = Math.Max(1D, measuredPoints + horizontalPadding);
                if (useSourceTextWidthUnits)
                    requestedWidth = Math.Ceiling(requestedWidth * 20D - 1e-9D) / 20D;
                // Document lengths are whole EMUs. Rounding the column and its two paddings must not leave less room than the text takes.
                if (style.AutoFitWidthUsesContentMinimum) requestedWidth += 3D / 12700D;
                double requestedPerColumn = requestedWidth / cell.ColumnSpan;
                for (int c = cell.Column; c < cell.Column + cell.ColumnSpan && c < cols &&
                    (!automaticImportedPreferences || cell.ColumnSpan == 1); c++) {
                    if (cell.ColumnSpan == 1 && sourcePreferredWidths != null) {
                        bool absoluteSource = style.AutoFitCellPreferredWidthPoints!.ContainsKey((rowIndex, cell.Column));
                        sourcePreferredWidths[c] = absoluteSource ? 0D : Math.Max(sourcePreferredWidths[c], requestedPerColumn);
                    }
                    if (cell.ColumnSpan == 1 && automaticImportedPreferences &&
                        !(style.ImportedColumnWidthFractions != null &&
                          c < style.ImportedColumnWidthFractions.Count && style.ImportedColumnWidthFractions[c].HasValue)) {
                        // An automatic cell after an absolute preference can
                        // grow the column to its unwrapped content. A following
                        // absolute cell restores the authored wrapping frame.
                        bool absolute = style.AutoFitCellPreferredWidthPoints?.ContainsKey((rowIndex, cell.Column)) == true;
                        trailingAutomaticPreferences[c] = absolute ? 0D : Math.Max(trailingAutomaticPreferences[c], requestedPerColumn);
                    }
                    if (cell.ColumnSpan == 1 && style.ImportedColumnWidthFractions != null &&
                        c < style.ImportedColumnWidthFractions.Count && style.ImportedColumnWidthFractions[c].HasValue) {
                        bool absolute = style.AutoFitCellPreferredWidthPoints != null &&
                            style.AutoFitCellPreferredWidthPoints.ContainsKey((rowIndex, cell.Column));
                        // A later absolute cell can wrap an earlier percentage
                        // cell. Later automatic content can grow that preference.
                        if (absolute) {
                            requestedPerColumn = style.AutoFitCellPreferredWidthPoints![(rowIndex, cell.Column)];
                            if (!precedingAbsolutePreferences[c]) preferredWidths[c] = 0D;
                        }
                        precedingAbsolutePreferences[c] = absolute;
                    }
                    if (requestedPerColumn > preferredWidths[c]) {
                        preferredWidths[c] = requestedPerColumn;
                    }
                }
                if (style.AutoFitWidthUsesContentMinimum || cell.TextRotation != 0) {
                    // Imported grids grow for unbreakable words and objects.
                    // Generic PDF technical-text heuristics are not a minimum
                    // width contract for an authored document table.
                    double wordWidth = cell.TextRotation != 0 ? orientedTextWidth : MeasureImportedTableTextWidth(cell, rowStandardFont, rowSize, options,
                        noWrapLayout: noWrapLayout ??= CreateImportedTableNoWrapLayout(cell, rowStandardFont, rowSize, options));
                    // Subtracting the padding again during layout must not
                    // round the inner width below the measured word width.
                    double minimum = Math.Max(wordWidth, MeasureTableCellObjectWidth(cell)) + horizontalPadding;
                    if (useSourceTextWidthUnits)
                        minimum = Math.Ceiling(minimum * 20D - 1e-9D) / 20D;
                    minimum = Math.Max(1D, minimum + .001D);
                    if (physicalMinimumWidths != null) {
                        double indivisible = cell.NoWrap || cell.TextRotation != 0 ? wordWidth :
                            MeasureImportedTableTextWidth(cell, rowStandardFont, rowSize, options, objectsOnly: true,
                            noWrapLayout: noWrapLayout ??= CreateImportedTableNoWrapLayout(cell, rowStandardFont, rowSize, options));
                        double physical = Math.Max(indivisible, MeasureTableCellObjectWidth(cell)) + horizontalPadding;
                        if (cell.ColumnSpan == 1)
                            physicalMinimumWidths[cell.Column] = Math.Max(physicalMinimumWidths[cell.Column], physical);
                        else physicalSpanMinimums!.Add((cell.Column, cell.ColumnSpan, physical));
                    }
                    if (cell.ColumnSpan == 1)
                        minimumWidths[cell.Column] = Math.Max(minimumWidths[cell.Column], minimum);
                    else
                        importedSpanMinimums.Add((cell.Column, cell.ColumnSpan, minimum, requestedWidth,
                            style.AutoFitCellPreferredWidthPoints?.ContainsKey((rowIndex, cell.Column)) == true));
                    continue;
                }
                AutoFitRunFontMeasure? runFonts = AutoFitRunFontMeasure.TryCreate(cell.Runs, cell.Text, rowStandardFont, rowSize, options);
                Func<string, double> measureRowText = runFonts != null ? runFonts.Measure : measureRowFont;
                double tokenWidth = 0D;
                if (tokens.Count == 0) {
                    tokenWidth = measureRowText(cell.Text);
                } else {
                    for (int tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++) {
                        tokenWidth = Math.Max(tokenWidth, measureRowText(tokens[tokenIndex]));
                    }
                }

                // Runs in their own face, such as inline code in a monospace font, are wider than the
                // row font suggests; their words set the column minimum so they do not break mid-word.
                // Code identifiers such as "search.maxResults" and short code values such as "Lumen site"
                // stay whole: they are kept apart from the generic token cap below.
                double codeTokenWidth = 0D;
                for (int runIndex = 0; runIndex < cell.Runs.Count; runIndex++) {
                    PdfTextRun run = cell.Runs[runIndex];
                    if (!run.StandardFont.HasValue && !run.FontSize.HasValue) continue;
                    PdfStandardFont runFont = run.StandardFont ?? rowStandardFont;
                    if (run.Bold) runFont = ChooseBold(runFont);
                    double runSize = run.FontSize?.ToPoints() ?? rowSize;
                    if (PdfStandardFontMapper.GetFontFamily(runFont) == PdfStandardFont.Courier) {
                        foreach (string codeToken in GetAutoFitCodeRunTokens(run.Text)) {
                            codeTokenWidth = Math.Max(codeTokenWidth, runFonts?.MeasureRunToken(runIndex, codeToken) ?? EstimateSimpleTextWidthForOptions(codeToken, runFont, runSize, options));
                        }
                        continue;
                    }
                    foreach (string runToken in GetAutoFitMinimumWidthTokens(run.Text, splitCamelCase: splitMinimumCamelCase)) {
                        tokenWidth = Math.Max(tokenWidth, runFonts?.MeasureRunToken(runIndex, runToken) ?? EstimateSimpleTextWidthForOptions(runToken, runFont, runSize, options));
                    }
                }
                codeTokenWidth = Math.Min(codeTokenWidth, rowSize * AutoFitMaximumCodeTokenEms);

                bool qualifiedIdentifierText = textProfile.IsQualifiedIdentifier;
                bool singleLetterNumericDelimitedCode = textProfile.IsSingleLetterNumericDelimitedCode;
                bool singleLetterNumericDelimitedCodeList = textProfile.IsSingleLetterNumericDelimitedCodeList;
                bool compactDateTimeText = textProfile.IsCompactDateTime;
                bool camelCaseText = textProfile.HasCamelCaseBreak && !textProfile.HasTechnicalBreakCharacters;
                bool shortCamelCaseText = textProfile.IsShortCamelCase;
                if (camelCaseText) {
                    if (!shortCamelCaseText || !useLargeDenseDelimitedCodeCap) {
                        double wholeCamelCaseWidth = measureRowText(cell.Text);
                        tokenWidth = Math.Max(tokenWidth, shortCamelCaseText ? wholeCamelCaseWidth : wholeCamelCaseWidth * 0.75D);
                    }
                }

                double singleLetterNumericDelimitedSegmentWidth = 0D;
                if (singleLetterNumericDelimitedCodeList) {
                    singleLetterNumericDelimitedSegmentWidth = MeasureSingleLetterNumericDelimitedSegmentWidth(
                        cell.Text,
                        measureRowText);
                    tokenWidth = Math.Max(tokenWidth, singleLetterNumericDelimitedSegmentWidth);
                } else if (singleLetterNumericDelimitedCode) {
                    singleLetterNumericDelimitedSegmentWidth = MeasureSingleLetterNumericDelimitedMinimumWidth(
                        cell.Text,
                        measureRowText);
                    tokenWidth = Math.Max(tokenWidth, singleLetterNumericDelimitedSegmentWidth);
                }

                double maximumTokenWidth = useDenseMinimumTokenWidth
                    ? denseMaximumTokenWidth
                    : defaultMaximumTokenWidth;
                if (textProfile.IsGuidLike) {
                    maximumTokenWidth = Math.Min(maximumTokenWidth, Math.Max(denseMaximumTokenWidth, rowSize * 4.5D));
                }

                if (qualifiedIdentifierText) {
                    double wholeQualifiedIdentifierWidth = measureRowText(cell.Text);
                    maximumTokenWidth = Math.Max(maximumTokenWidth, wholeQualifiedIdentifierWidth * 0.65D);
                }

                if (!useLargeDenseCamelCaseCap
                    && !singleLetterNumericDelimitedCode
                    && !singleLetterNumericDelimitedCodeList
                    && textProfile.IsUppercaseDelimitedCode) {
                    maximumTokenWidth = Math.Max(maximumTokenWidth, rowSize * 4.5D);
                }

                if (useLargeDenseTechnicalTable &&
                    !singleLetterNumericDelimitedCode &&
                    !singleLetterNumericDelimitedCodeList &&
                    textProfile.IsUppercaseDelimitedCode) {
                    maximumTokenWidth = Math.Min(maximumTokenWidth, Math.Max(1D, rowSize * 2.6D));
                }

                if (singleLetterNumericDelimitedCode || singleLetterNumericDelimitedCodeList) {
                    maximumTokenWidth = Math.Max(maximumTokenWidth, singleLetterNumericDelimitedSegmentWidth);
                }

                if (compactDateTimeText) {
                    maximumTokenWidth = Math.Min(maximumTokenWidth, Math.Max(tokenWidth, rowSize * 4D));
                }

                if (camelCaseText) {
                    if (!shortCamelCaseText || !useLargeDenseDelimitedCodeCap) {
                        maximumTokenWidth = Math.Max(maximumTokenWidth, shortCamelCaseText ? tokenWidth : rowSize * 6.5D);
                    }
                }
                requestedWidth = Math.Max(1D, System.Math.Max(Math.Max(Math.Min(tokenWidth, maximumTokenWidth), codeTokenWidth), MeasureTableCellObjectWidth(cell)) + horizontalPadding);
                requestedPerColumn = requestedWidth / cell.ColumnSpan;
                for (int columnIndex = cell.Column; columnIndex < cell.Column + cell.ColumnSpan && columnIndex < cols; columnIndex++) {
                    if (requestedPerColumn > minimumWidths[columnIndex]) {
                        minimumWidths[columnIndex] = requestedPerColumn;
                    }
                }
            }
        }

        for (int columnIndex = 0; columnIndex < cols; columnIndex++) {
            double? authoredPreference = GetOptionalColumnWidth(style.AutoFitColumnPreferredWidthPoints, columnIndex,
                "Table preferred column widths must be positive finite values.");
            if (sourcePreferredWidths != null)
                sourcePreferredWidths[columnIndex] = Math.Max(authoredPreference!.Value,
                    sourcePreferredWidths[columnIndex]);
            if (authoredPreference.HasValue && !(style.ImportedColumnWidthFractions != null &&
                columnIndex < style.ImportedColumnWidthFractions.Count && style.ImportedColumnWidthFractions[columnIndex].HasValue))
                // Absolute cells can wrap their own content. Later automatic
                // cells retain a larger unwrapped preference when needed.
                preferredWidths[columnIndex] = Math.Max(minimumWidths[columnIndex],
                    Math.Max(authoredPreference.Value, trailingAutomaticPreferences[columnIndex]));
            if (preferredWidths[columnIndex] <= 0D) {
                preferredWidths[columnIndex] = 1D;
            }

            if (minimumWidths[columnIndex] <= 0D) {
                // A column no cell occupies alone can be narrower than a point.
                minimumWidths[columnIndex] = Math.Min(1D, authoredPreference ?? 1D);
            }
        }

        // A merged cell constrains the sum of its columns. Apply it after
        // single-column minima so unequal authored grids grow only by a deficit.
        foreach (var span in importedSpanMinimums) {
            int endColumn = Math.Min(cols, span.Column + span.Span);
            if (automaticImportedPreferences) {
                ApplyImportedAutomaticSpanMinimum(minimumWidths, preferredWidths, span.Column, endColumn,
                    span.Width - Math.Max(0, endColumn - span.Column - 1) * style.CellSpacing.ToPoints());
                // A merged cell's own absolute preference permits wrapping,
                // including an explicit zero. Automatic cells still contribute
                // their unwrapped preference despite absolute cells in other rows.
                if (!span.HasAbsolutePreference)
                    ApplyImportedAutomaticSpanPreference(preferredWidths, span.Column, endColumn,
                        span.PreferredWidth - Math.Max(0, endColumn - span.Column - 1) * style.CellSpacing.ToPoints());
                continue;
            }
            double available = 0D;
            for (int column = span.Column; column < endColumn; column++)
                available += minimumWidths[column];
            double deficit = span.Width - available - Math.Max(0, endColumn - span.Column - 1) * style.CellSpacing.ToPoints();
            if (deficit <= 0D) continue;
            for (int column = span.Column; column < endColumn; column++)
                minimumWidths[column] += available > 0D
                    ? deficit * minimumWidths[column] / available
                    : deficit / (endColumn - span.Column);
        }
        if (style.AutoFitColumnPreferredWidthPoints != null)
            for (int column = 0; column < cols; column++)
                preferredWidths[column] = Math.Max(preferredWidths[column], minimumWidths[column]);
        if (physicalMinimumWidths != null && sourcePreferredWidths != null) {
            foreach (var span in physicalSpanMinimums!) {
                int endColumn = Math.Min(cols, span.Column + span.Span);
                ApplyImportedAutomaticSpanMinimum(physicalMinimumWidths, sourcePreferredWidths, span.Column, endColumn,
                    span.Width - Math.Max(0, endColumn - span.Column - 1) * style.CellSpacing.ToPoints());
            }
            foreach (var span in importedSpanMinimums) {
                if (!span.HasAbsolutePreference) {
                    int endColumn = Math.Min(cols, span.Column + span.Span);
                    ApplyImportedAutomaticSpanPreference(sourcePreferredWidths, span.Column, endColumn,
                        span.PreferredWidth - Math.Max(0, endColumn - span.Column - 1) * style.CellSpacing.ToPoints());
                }
            }
            for (int column = 0; column < cols; column++)
                sourcePreferredWidths[column] = Math.Max(sourcePreferredWidths[column], physicalMinimumWidths[column]);
        }
        return new AutoFitTableMeasurements(profiles, preferredWidths, minimumWidths, paddingWidths,
            sourcePreferredWidths, physicalMinimumWidths);
    }

    /// <summary>Word measures the unwrapped text of a cell up to its widest page, 22 inches; longer text asks for no more room.</summary>
    private const double MaximumImportedLineWidth = 1584D;

    private static double IntrinsicBorderHalfWidth(bool enabled, PdfCellBorderSide? side, PdfCellBorder border) {
        PdfCellBorderSide? resolved = enabled ? ResolveCellBorderSide(side, border) : null;
        return IsRenderableCellBorderSide(resolved) ? resolved!.PaintThickness / 2D : 0D;
    }

}
