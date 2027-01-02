using System.Xml;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportItem? ReadObject(CrystalRecordReader records, ushort bandType, int bandIndex, bool printAtPageBottom) {
        int start = records.Position;
        var source = records.ReadRecord(out ushort tag, out ushort? schema);
        if (schema == Schema && tag == CrystalChartRecords.OpeningTag) {
            Require(bandType == 0x008d, "Chart section");
            return ReadChart(records, source);
        }
        Require(schema == Schema && tag is 0x00a3 or 0x00a5 or 0x009f or 0x00aa or 0x00ac or 0x00af or 0x00b1 or CrystalCrossTabRecords.OpeningTag,
            "Unsupported band object");
        if (tag == 0x00a3) return ReadPositionedSubreport(records, source, start, bandType);
        if (tag == CrystalCrossTabRecords.OpeningTag) {
            Require(bandType == 0x008d, "Cross-tab section");
            return ReadCrossTabItem(records, source);
        }
        if (tag == 0x00aa) return ReadLine(records, source, bandType, bandIndex, printAtPageBottom);
        if (tag == 0x00ac) return ReadBox(records, source, bandType, bandIndex);
        if (tag is 0x00af or 0x00b1) return ReadPicture(records, source, bandType, tag == 0x00b1);
        var geometry = source.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry, out bool repositorySnapshot,
            _isVersionEleven && !_subreport && tag == 0x00a5 && bandType == 0x0093
                ? RepositoryReferenceKind.Classic : RepositoryReferenceKind.None);
        var (left, top) = ReadObjectPosition(records);
        Require(width > 0 && height > 0, "Object geometry");
        int alignmentCode = ReadObjectFormat(records, out bool canGrow, out var visibility, supportsVisibility: true,
            validateGrowthOptions: true, supportsDisplayString: tag == 0x009f && (bandType == 0x0095 || (_isVersionFourteen && bandType == 0x008f)), allowLegacyProperties: true,
            supportsToolTip: tag == 0x009f, repositorySnapshot: repositorySnapshot,
            allowAlternateAlignment: _isVersionFourteen && !_subreport && tag == 0x009f && bandType == 0x0099,
            hierarchyHeader: _currentGroup?.ParentIdField is not null && tag == 0x009f && bandType == 0x0097);
        var alignment = TextAlignment(alignmentCode);
        var border = ReadTextBorder(records);

        var expressions = new List<ReportExpression>();
        FieldPrintFormat formatting = default;
        ReportTextRunFormat[]? runFormats = null;
        PrintFont font;
        bool isFieldHeading = false;
        bool clipOverflow = false;
        bool hasFixedScalarClipping = false;
        bool truncateWrappedLines = false;
        bool isFixedRightAlignedTitle = false;
        int flowRunCount = 0;
        string? flowLabel = null;
        ReportNumericHighlights? highlights = null;
        ReportTextConditions? conditions = null;
        bool usesInlineTabs = false;
        bool reportDates = false;
        if (tag == 0x00a5) {
            conditions = BindTextConditions(visibility, null, null, bandType);
            var (heading, paragraphs) = ReadTextHeader(source);
            var (paragraphAlignment, runCount) = ReadParagraph(records.ReadRecord(0x00c0, Schema));
            Require(visibility.FixedFooterParagraph ? paragraphAlignment == 4 : paragraphAlignment is 1 or 2 or 3,
                "Styled text paragraph");
            Require(runCount <= records.Remaining / 4, "Styled text paragraph runs");
            if (alignmentCode == 0) alignment = TextAlignment(paragraphAlignment);
            if (visibility.FixedFooterParagraph) {
                Require(conditions is null, "Conditional fixed page footer paragraph");
                alignment = ReportTextAlignment.Justify;
            }
            Require(!repositorySnapshot || (runCount == 1 && (!canGrow || visibility.FixedFooterParagraph) && heading == 0),
                "Repository text snapshot paragraph");
            var firstRun = records.ReadRecord(out ushort runTag, out ushort? runSchema);
            Require(runSchema == Schema && runTag is 0x00c2 or 0x00c4, "Initial text run");
            Require(!repositorySnapshot || runTag == 0x00c2, "Repository text snapshot requires a stored literal");
            if (runTag == 0x00c4) {
                Require(runCount >= 3 && bandType is (0x0091 or 0x008f) && !canGrow, "Calculated text paragraph layout");
                runFormats = ReadCalculatedTextRuns(records, firstRun, bandType, runCount, expressions, out font);
                clipOverflow = height < 2 * font.Size;
            } else {
                reportDates = bandType is 0x008d or 0x0091 && runCount is 4 or 6;
                Require(reportDates || (runCount <= 4 && (runCount != 4 || (bandType == 0x0093 && !canGrow))),
                    "Styled text paragraph runs");
                bool fixedReportTitle = bandType == 0x008d && runCount == 1 && heading == 0 && !canGrow && _embeddedBand is null
                    && visibility is { Suppressed: false, Condition: null };
                var firstLiteral = ReadLiteralRun(records, firstRun, out font, fixedReportTitle: fixedReportTitle,
                    repositorySnapshot: repositorySnapshot);
                expressions.Add(firstLiteral);
                _usesImpactTitle |= font.Name == "Impact" && firstLiteral.Source.Length != 0;
                if (reportDates) {
                    runFormats = ReadReportDateRuns(records, bandType, runCount, font, expressions, out usesInlineTabs);
                } else if (runCount is 2 or 3) {
                    formatting = ReadLiteralLeadingField(records, bandType, runCount, canGrow, font, expressions,
                        out bool isString, out usesInlineTabs);
                    clipOverflow = isString && height < 2 * font.Size;
                } else if (runCount == 4) {
                    ReadPageTotalRuns(records, font, expressions);
                    flowRunCount = 2;
                } else {
                    Require(!canGrow || visibility.FixedFooterParagraph, "Growing text object");
                }
            }
            records.ReadRecord(0x00c1, Schema);
            if (paragraphs > 1) {
                Require(heading == 0 && runCount == 1 && runTag == 0x00c2 && !repositorySnapshot && !visibility.FixedFooterParagraph,
                    "Several paragraphs with fields or mixed styling");
                var lines = new System.Text.StringBuilder(expressions[0].Source);
                for (int i = 1; i < paragraphs; i++) {
                    _token.ThrowIfCancellationRequested();
                    var next = ReadParagraph(records.ReadRecord(0x00c0, Schema));
                    Require(next == (paragraphAlignment, 1), "Several paragraphs with different alignment");
                    lines.Append('\n').Append(ReadLiteralRun(records, out var nextFont).Source);
                    Require(nextFont == font, "Several paragraphs with different fonts");
                    records.ReadRecord(0x00c1, Schema);
                }
                expressions[0] = new CrystalStaticExpression(lines.ToString());
            }
            if (heading == 1) {
                var headingTarget = records.ReadRecord(0x0166, Schema);
                Require(ReadString(headingTarget).Length != 0 && headingTarget.Remaining == 0, "Field heading reference");
                isFieldHeading = true;
            }
            records.ReadRecord(0x00a6, Schema);
        } else {
            Require(source.TryReadFieldObjectReference(_limits.MaxTextCharacters, ref _remainingCharacters, out var field,
                out int highlightCount),
                "Conflicting field references or unsupported field overrides");
            var (expression, fieldType, explicitFormat) = field.Pool == 1 && _orderedFields.Contains(field.Index)
                ? (BindDetailPrintProgram(field, bandType, visibility), _computedFields[field.Index].Type, null)
                : ResolvePrintField(field, bandType);
            var calendarField = GetCalendarField(field);
            Require(!canGrow || (fieldType == CrystalSavedFieldType.String && !expression.DependsOnPage), "Growing field object");
            if (bandType == 0x0095) flowLabel = field.Name;
            // The producer can use Number formatting for a calculated Currency sum.
            // Conditions still receive the exact unformatted amount.
            var conditionType = field.Pool == 2 && _sums.TryGetValue(field.Index, out var sum) && sum.SumCalculatedCurrency
                ? CrystalSavedFieldType.Currency : fieldType;
            font = ReadFont(records, conditionalField: conditionType,
                allowCalibriDetail: _isVersionEleven && !_subreport && bandType == 0x0095 && fieldType == CrystalSavedFieldType.String,
                allowLogicalSummaryFont: _isVersionFourteen && !_subreport && bandType is 0x008f or 0x0099 && field.Pool == 2);
            _usesCalibriDetails |= font.Name == "Calibri" && visibility is not { Suppressed: true, Condition: null };
            _usesLogicalSummaryFont |= font.Name == "MS Shell Dlg" && visibility is not { Suppressed: true, Condition: null };
            conditions = BindTextConditions(visibility, font.ColorCondition, conditionType, bandType);
            bool usesCurrent = conditions?.SuppressionUsesCurrentField == true || conditions?.TextColor?.DependsOnCurrentField == true;
            Require(!usesCurrent || !expression.DependsOnPage, "Current-field condition on a page counter");
            Require((visibility.DisplayString is null && !usesCurrent)
                || expression is not CrystalDeclarativeFormula { UsesRandom: true }, "Unstable calculated field in a print condition");
            if (visibility.AlternateAlignment) {
                Require(!canGrow && !visibility.Suppressed && conditions is null && border == default
                    && fieldType == CrystalSavedFieldType.Number && expression is CrystalDeclarativeFormula { UsesGroupSummary: true },
                    "Alternate alignment outside a fixed numeric group calculation");
                _usesAlternateAlignment = true;
            }
            bool xiFooterNumber = IsXiPageFooterNumber(field, bandType);
            bool isPageNumber = field is ("Page Number", 3, 17) || xiFooterNumber;
            formatting = ReadFieldFormats(records, fieldType, explicitFormat, isPageNumber: isPageNumber, calendarField: calendarField,
                allowHtmlHeader: field.Pool == 1 && bandType == 0x0091,
                allowLegacyClipping: xiFooterNumber || (UsesLegacyPositionedLayout && (fieldType == CrystalSavedFieldType.Number || isPageNumber)));
            if (fieldType == CrystalSavedFieldType.Boolean) expression = DisplayBoolean(expression, formatting.BooleanStyle);
            clipOverflow = formatting.ClipOverflow;
            _usesNumericClipping |= clipOverflow && visibility is not { Suppressed: true, Condition: null };
            if (visibility.DisplayString is { } display) {
                bool summary = bandType == 0x008f && field.Pool == 2 && display.DisplaysCurrentNumber
                    && _sums.TryGetValue(field.Index, out var aggregate) && aggregate.Operation == ReportSummaryOperation.Sum;
                Require(!display.GridDisplay && display.DisplayFieldType == fieldType && ((bandType == 0x0095 && field.Pool is 0 or 1) || summary)
                    && !(field.Pool == 1 && _orderedFields.Contains(field.Index)) && !expression.DependsOnPage
                    && !formatting.SuppressZero,
                    "Conditional display string field");
                // The aggregate is the current value. Other database references in its display
                // expression use the last selected record in the report footer.
                Require(display.Formula?.RequiresDetailRows != true || BindRecordScope(bandType), "Display string record scope");
            }
            if (calendarField is CalendarField.DataDate or CalendarField.DataTime) {
                if (visibility is { Suppressed: true, Condition: null }) {
                    // Keep the hidden object's layout without binding a value the report never reads.
                    expression = new CrystalStaticExpression(string.Empty);
                    formatting = default;
                } else {
                    _requiresDataRefresh = true;
                }
            }
            Require(!formatting.InlineHtml || (!canGrow
                && expression is CrystalStaticExpression or CrystalDeclarativeFormula { RequiresPrintPass: false }
                && visibility is { Suppressed: false, Condition: null, DisplayString: null }
                && conditions is null && height >= 2 * font.Size), "HTML formula field presentation");
            Require(!formatting.SuppressZero || !expression.DependsOnPage, "Numeric zero layout on a page counter");
            expressions.Add(formatting.RequiresNonNegativeInteger ? new CrystalNonNegativeIntegerExpression(expression) : expression);
            bool fixedSpecialField = calendarField == CalendarField.PrintDate || IsGroupNameField(field, bandType);
            if (!canGrow && alignment == ReportTextAlignment.Left
                && (fixedSpecialField || (field.Pool is 0 or 1 && fieldType == CrystalSavedFieldType.String))) {
                clipOverflow = height < 2 * font.Size;
                truncateWrappedLines = !clipOverflow;
            }
            if (formatting.InlineHtml) truncateWrappedLines = true;
            hasFixedScalarClipping = formatting.ClipOverflow || (fixedSpecialField && clipOverflow);
            isFixedRightAlignedTitle = _isVersionFourteen && !_subreport && bandType == 0x008d && field.Pool == 1 && !canGrow
                && alignment == ReportTextAlignment.Right && height < 2 * font.Size && border == default
                && visibility is { Suppressed: false, Condition: null, Hyperlink: null }
                && font is { Name: "Arial", Italic: false, Underline: false, ColorCondition: null }
                && expression.Definition is ReportExpressionDefinition.Literal { Text.Length: > 0 } heading
                && heading.Text.IndexOfAny(['\r', '\n', '\t']) < 0;
            if (fieldType is CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency
                && alignmentCode == 0) {
                alignment = ReportTextAlignment.NumericRight;
            }
            if (highlightCount != 0) {
                Require(fieldType is CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32
                    or CrystalSavedFieldType.Currency or CrystalSavedFieldType.Number, "Highlights on a non-numeric field");
                Require(font.ColorCondition is null, "Combined conditional font color and numeric highlights");
                highlights = ReadHighlights(records, highlightCount);
            }
            Require(records.ReadRecord(0x00a0, Schema).Remaining == 0, "Field object boundary");
        }

        bool detailPageText = bandType == 0x0095 && expressions.Any(expression => expression.DependsOnPage);
        Require(!detailPageText || (tag == 0x009f && expressions.Count == 1 && conditions is null
            && !canGrow && !visibility.Suppressed && visibility.DisplayString is null), "Conditional detail page counter");
        return new ReportTextItem(new ReportRectangle(left, top, width, height), expressions, font.Size,
            alignment, font.Bold, formatting.Pattern, new ReportTextDecoration(font.Underline, border.Top, border.Bottom),
            isFieldHeading, new ReportTextAppearance(font.Italic, font.Color, border.Fill, border.Frame, border.Shadow) {
                FontFamily = font.Name,
                BorderRgb = border.Rgb
            }, clipOverflow: clipOverflow, flowRunCount: flowRunCount, flowLabel: flowLabel, numericHighlights: highlights,
            conditions: conditions, runFormats: runFormats) {
                DeferToDetailPage = detailPageText,
                NumberCulture = formatting.Culture,
                HasFixedScalarClipping = hasFixedScalarClipping,
                IsFixedRightAlignedTitle = isFixedRightAlignedTitle,
                GregorianDate = formatting.GregorianDate,
                AppendTwelveHourClock = formatting.AppendTwelveHourClock,
                InterpretInlineHtml = formatting.InlineHtml,
                SuppressZeroDisplay = formatting.SuppressZero,
                DisplayText = visibility.DisplayString?.Formula,
                ToolTip = visibility.ToolTip,
                Hyperlink = visibility.Hyperlink,
                IsRepositorySnapshot = repositorySnapshot,
                UsesInlineTabs = usesInlineTabs,
                UsesSingleLineRichLayout = reportDates && canGrow,
                Grows = (tag == 0x009f || reportDates) && canGrow,
                MustFitAuthoredHeight = visibility.FixedFooterParagraph,
                TruncateWrappedLines = truncateWrappedLines
            };
    }

    private ReportTextConditions? BindTextConditions(ObjectVisibility visibility, CrystalPrintCondition? color,
        CrystalSavedFieldType? fieldType, ushort bandType) {
        var suppress = visibility.Condition is { } condition ? BindFieldCondition(condition, fieldType) : null;
        Require(suppress?.UsesRecordNumber != true || bandType == 0x0095, "Record number visibility outside detail");
        if (suppress is null && color is null && !visibility.Suppressed) return null;
        Require(color?.UsesGroupSummary != true || (_groupAreaCount == 0 && bandType is 0x0097 or 0x0099),
            "Conditional font group scope");
        Require((suppress?.Formula?.RequiresDetailRows != true && color?.Formula?.RequiresDetailRows != true) || BindRecordScope(bandType),
            "Conditional formatting record scope");
        return new ReportTextConditions(suppress?.Formula, color?.Formula, visibility.Suppressed);
    }

    internal static (int Heading, int Paragraphs) ReadTextHeader(CrystalRecordReader source) {
        Require(source.Consume(new byte[8]), "Text object prefix");
        int paragraphs = source.ReadUInt16();
        Require(paragraphs > 0, "Empty text object");
        Require(source.ReadInt32() == 0, "Text object options");
        int heading = source.ReadUInt16();
        Require(heading is 0 or 1 && source.Remaining == 0, "Text heading options");
        return (heading, paragraphs);
    }

    internal static (int Alignment, int Runs) ReadParagraph(CrystalRecordReader paragraph) {
        Require(paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0, "Text paragraph indentation");
        int alignment = paragraph.ReadNarrow();
        Require(alignment is >= 1 and <= 4 && paragraph.ReadUInt16() == 0, "Styled text paragraph");
        int runs = paragraph.ReadUInt16();
        Require(runs > 0 && paragraph.ReadNarrow() == 0 && paragraph.ReadInt32() == 65536
            && (runs == 1 && alignment != 4 && paragraph.Remaining == 0 || paragraph.Matches([0])), "Styled text paragraph runs");
        return (alignment, runs);
    }

    private static ReportTextAlignment TextAlignment(int value) => value switch {
        2 => ReportTextAlignment.Center,
        3 => ReportTextAlignment.Right,
        _ => ReportTextAlignment.Left
    };

    private FieldPrintFormat ReadLiteralLeadingField(CrystalRecordReader records, ushort bandType, int runCount, bool canGrow,
        PrintFont font, List<ReportExpression> expressions, out bool isString, out bool usesInlineTabs) {
        var reference = ReadEmbeddedFieldReference(records);
        bool pageNumber = reference is ("Page Number", 3, 17);
        bool groupName = IsGroupNameField(reference, bandType);
        Require(pageNumber ? runCount == 2 && bandType == 0x0093 : (reference.Pool == 0 || groupName) && !canGrow,
            "Embedded text field or layout");
        var (expression, fieldType, format) = ResolvePrintField(reference, bandType);
        Require(pageNumber || fieldType is CrystalSavedFieldType.String or CrystalSavedFieldType.DateTime,
            "Embedded text field type");
        isString = fieldType == CrystalSavedFieldType.String;
        var embedded = groupName ? EmbeddedFieldKind.SpecialField : pageNumber ? EmbeddedFieldKind.None : EmbeddedFieldKind.Database;
        var formatting = ReadEmbeddedFieldFormat(records, font, fieldType, format, embedded, isPageNumber: pageNumber);
        expressions.Add(expression);
        usesInlineTabs = false;
        if (runCount == 3) {
            var literal = ReadLiteralRun(records, records.ReadRecord(0x00c2, Schema), out var lastFont, allowTab: groupName);
            Require(lastFont == font, "Mixed embedded text styling");
            usesInlineTabs = groupName && literal.Source.IndexOf('\t') >= 0;
            expressions.Add(literal);
        }
        return formatting;
    }

    private ReportTextRunFormat[] ReadCalculatedTextRuns(CrystalRecordReader records, CrystalRecordReader firstRun,
        ushort bandType, int runCount, List<ReportExpression> expressions, out PrintFont font) {
        var (titleExpression, titleType, titleFormat) = ResolveCalculatedTextField(firstRun, bandType);
        Require(titleType == CrystalSavedFieldType.String, "Embedded calculated title");
        font = ReadFont(records);
        ReadEmbeddedFieldStyles(records, titleType, titleFormat, EmbeddedFieldKind.Calculated);
        expressions.Add(titleExpression);
        var formats = new ReportTextRunFormat[runCount];
        for (int i = 1; i < runCount; i++) {
            _token.ThrowIfCancellationRequested();
            var run = records.ReadRecord(out ushort tag, out ushort? schema);
            Require(schema == Schema && tag is 0x00c2 or 0x00c4, "Calculated title text run");
            if (tag == 0x00c2) {
                expressions.Add(ReadLiteralRun(records, run, out var literalFont));
                Require(literalFont == font, "Mixed embedded text styling");
                continue;
            }
            var (expression, type, format) = ResolveCalculatedTextField(run, bandType);
            var formatting = ReadEmbeddedFieldFormat(records, font, type, format, EmbeddedFieldKind.Calculated);
            Require(!formatting.SuppressZero, "Embedded calculated number zero layout");
            expressions.Add(expression);
            formats[i] = new ReportTextRunFormat(formatting.Pattern, formatting.Culture, formatting.GregorianDate,
                formatting.AppendTwelveHourClock);
        }
        return formats;
    }

    private (ReportExpression Expression, CrystalSavedFieldType Type, string? Format) ResolveCalculatedTextField(
        CrystalRecordReader run, ushort bandType) {
        var reference = DecodeEmbeddedFieldReference(run);
        Require(reference.Pool == 1, "Embedded calculated text field");
        var (expression, type, format) = ResolvePrintField(reference, bandType);
        Require(type is (CrystalSavedFieldType.String or CrystalSavedFieldType.Number or CrystalSavedFieldType.DateTime)
            && !expression.DependsOnPage, "Embedded calculated text field type or scope");
        return (expression, type, format);
    }

    private CrystalStaticExpression ReadLiteralRun(CrystalRecordReader records, out PrintFont font) =>
        ReadLiteralRun(records, records.ReadRecord(0x00c2, Schema), out font);

    private CrystalStaticExpression ReadLiteralRun(CrystalRecordReader records, CrystalRecordReader text, out PrintFont font,
        bool allowTab = false, bool fixedReportTitle = false, bool repositorySnapshot = false) {
        string literal = repositorySnapshot || (fixedReportTitle && _isVersionFourteen)
            ? ReadSingleLineLiteral(text, repositorySnapshot)
            : text.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, allowTab: allowTab);
        var expression = new CrystalStaticExpression(literal);
        Require(text.ReadInt32() == 0 && text.Remaining == 0, "Text character spacing");
        font = ReadFont(records, allowImpactTitle: fixedReportTitle);
        Require(records.ReadRecord(0x00c3, Schema).Remaining == 0, "Literal text boundary");
        return expression;
    }

    private string ReadSingleLineLiteral(CrystalRecordReader text, bool repositorySnapshot) {
        string literal = text.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters, utf8Text: true);
        Require((!repositorySnapshot || !string.IsNullOrWhiteSpace(literal)) && literal.IndexOfAny(['\r', '\n', '\t']) < 0,
            repositorySnapshot ? "Repository text snapshot literal" : "Single-line report title");
        try {
            return XmlConvert.VerifyXmlChars(literal);
        } catch (XmlException ex) {
            throw new ReportException("CRYSTAL_PRINT_UNSUPPORTED", "Layout", "A static text object contains invalid text characters.", ex);
        }
    }

    private (string Name, int Pool, int Index) ReadEmbeddedFieldReference(CrystalRecordReader records) =>
        DecodeEmbeddedFieldReference(records.ReadRecord(0x00c4, Schema));

    private (string Name, int Pool, int Index) DecodeEmbeddedFieldReference(CrystalRecordReader field) {
        Require(field.TryReadEmbeddedFieldReference(_limits.MaxTextCharacters, ref _remainingCharacters, out var reference),
            "Embedded text field metadata");
        return reference;
    }

    private FieldPrintFormat ReadEmbeddedFieldFormat(CrystalRecordReader records, PrintFont expectedFont,
        CrystalSavedFieldType type, string? format, EmbeddedFieldKind embedded, bool isPageNumber = false) {
        Require(ReadFont(records) == expectedFont, "Mixed embedded text styling");
        return ReadEmbeddedFieldStyles(records, type, format, embedded, isPageNumber);
    }

    private FieldPrintFormat ReadEmbeddedFieldStyles(CrystalRecordReader records, CrystalSavedFieldType type,
        string? format, EmbeddedFieldKind embedded, bool isPageNumber = false) {
        var formatting = ReadFieldFormats(records, type, format, embedded, isPageNumber);
        Require(records.ReadRecord(0x00c5, Schema).Remaining == 0, "Embedded text field boundary");
        return formatting;
    }

    private void ReadPageTotalRuns(CrystalRecordReader records, PrintFont font, List<ReportExpression> expressions) {
        Require(ReadEmbeddedFieldReference(records) == ("Print Date", 3, 0), "Embedded text field metadata");
        ReadEmbeddedFieldFormat(records, font, CrystalSavedFieldType.DateTime, "d", EmbeddedFieldKind.SpecialField);
        expressions.Add(new CrystalStaticExpression("Print Date", scope => PrintDate(scope).ToString("d", scope.Culture),
            definition: new ReportExpressionDefinition.PrintDate(AsText: true)));
        expressions.Add(ReadLiteralRun(records, out var separatorFont));
        Require(separatorFont == font, "Mixed embedded text styling");
        Require(ReadEmbeddedFieldReference(records) == ("Page N of M", 3, 16), "Embedded text field metadata");
        ReadEmbeddedFieldFormat(records, font, CrystalSavedFieldType.String, null, EmbeddedFieldKind.SpecialField);
        expressions.Add(BindPageTotal(0x0093));
        _requiresPrintDate = true;
    }

    private ReportTextRunFormat[] ReadReportDateRuns(CrystalRecordReader records, ushort bandType, int runCount, PrintFont baseFont,
        List<ReportExpression> expressions, out bool usesInlineTabs) {
        var formats = new ReportTextRunFormat[runCount];
        usesInlineTabs = false;
        ReadDate(1, ("Print Date", 3, 0));
        for (int i = 2; i < runCount - 1; i++) {
            var literal = ReadLiteralRun(records, records.ReadRecord(0x00c2, Schema), out var font, allowTab: true);
            usesInlineTabs |= literal.Source.IndexOf('\t') >= 0;
            expressions.Add(literal);
            formats[i] = RunAppearance(font);
        }
        ReadDate(runCount - 1, ("Modification Date", 3, 2));
        return formats;

        void ReadDate(int index, (string Name, int Pool, int Index) expected) {
            var reference = ReadEmbeddedFieldReference(records);
            Require(reference == expected, "Embedded report date field");
            var (expression, type, format) = ResolvePrintField(reference, bandType);
            var font = ReadFont(records);
            var appearance = RunAppearance(font);
            var formatting = ReadEmbeddedFieldStyles(records, type, format, EmbeddedFieldKind.SpecialField);
            expressions.Add(expression);
            formats[index] = new ReportTextRunFormat(formatting.Pattern, formatting.Culture, formatting.GregorianDate,
                formatting.AppendTwelveHourClock) { Bold = appearance.Bold, TextRgb = appearance.TextRgb };
        }

        ReportTextRunFormat RunAppearance(PrintFont font) {
            Require((font with { Bold = baseFont.Bold, Color = baseFont.Color }) == baseFont, "Unqualified report date text styling");
            return new ReportTextRunFormat {
                Bold = font.Bold == baseFont.Bold ? null : font.Bold,
                TextRgb = font.Color == baseFont.Color ? null : font.Color
            };
        }
    }

    private CrystalStaticExpression BindPageTotal(ushort bandType) {
        _reportHeaderRequiresPageCount |= bandType == 0x008d;
        _headerRequiresPageCount |= bandType == 0x0091;
        _footerRequiresPageCount |= bandType == 0x0093;
        return new CrystalStaticExpression("Page N of M", PageLabel,
            dependsOnPage: true, definition: new ReportExpressionDefinition.PageNumber(IncludeTotal: true));
    }

    internal static string PageLabel(ReportScope scope) =>
        string.Format(scope.Culture, "Page {0} of {1}", scope.PageNumber,
            scope.PageCount ?? throw new ReportException("REPORT_PAGE_TOTAL_MISSING", "Page N of M", "The page count is not available."));

    internal static void ReadPictureBorder(CrystalRecordReader wrapper) {
        var border = wrapper.ReadRecord(0x00ec, Schema);
        Require(border.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255,
            0, 0, 0, 20, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]), "Embedded picture border");
    }

    internal static (int X, int Y) ReadPictureScale(CrystalRecordReader scale) {
        Require(scale.Remaining == 32 && scale.Consume(new byte[8]), "Embedded picture scaling or crop");
        int x = scale.ReadSignedInt32();
        int y = scale.ReadSignedInt32();
        Require(x > 0 && y > 0 && scale.Matches(new byte[16]), "Embedded picture scaling or crop");
        return (x, y);
    }

    internal static (int Ordinal, bool Classic) ReadPictureReference(CrystalRecordReader embedding) {
        int ordinal = embedding.ReadInt32();
        Require(ordinal > 0 && embedding.Consume([0, 0, 0, 0, 0, 1]), "Embedded picture reference");
        bool classic = embedding.Remaining == 0;
        Require(classic || embedding.Matches([0, 0]), "Embedded picture reference");
        return (ordinal, classic);
    }

    private ReportItem ReadPicture(CrystalRecordReader records, CrystalRecordReader source, ushort bandType, bool fromRecord) {
        var picture = source.ReadRecord(0x00ae, Schema);
        var geometry = picture.ReadRecord(0x009e, Schema);
        var repositoryKind = (_isVersionEleven && !_subreport, bandType) switch {
            (true, 0x008d) => RepositoryReferenceKind.Enterprise,
            (true, 0x0093) => RepositoryReferenceKind.Classic,
            _ => RepositoryReferenceKind.None
        };
        var (width, height) = ReadObjectSize(geometry, out bool repositorySnapshot, repositoryKind);
        var (left, top) = ReadObjectPosition(records);
        var binding = fromRecord ? source.ReadPictureBinding(_limits.MaxTextCharacters, ref _remainingCharacters) : default;
        Require(width > 0 && height > 0 && picture.Matches([0, 0, 0, 0]) && (fromRecord || source.Matches([0, 0, 0, 0])),
            "Embedded picture dimensions or options");
        Require(ReadObjectFormat(records, out bool canGrow, out var navigation, supportsVisibility: false,
            repositorySnapshot: repositorySnapshot, expectedTail: fromRecord ? FitToBoxObjectFormatTail : null) == 0
            && !canGrow, "Embedded picture alignment");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        ReadPictureBorder(wrapper);
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0, "Embedded picture conditions");
        var (scaleX, scaleY) = ReadPictureScale(records.ReadRecord(0x0009, Schema));
        if (fromRecord) {
            Require(_isVersionFourteen && !_subreport && bandType == 0x0097 && !repositorySnapshot
                && _currentGroup?.ParentIdField is not null && BindRecordScope(bandType)
                && (uint)binding.Index < (uint)_fields.Count && _fields[binding.Index].IsApplicationPicture
                && _fields[binding.Index].Name == binding.Name && records.ReadRecord(0x00b2, Schema).Remaining == 0,
                "Record picture binding");
            Require(MatchesPictureScale(width, binding.Width, 1440, scaleX)
                && MatchesPictureScale(height, binding.Height, 1440, scaleY), "Record picture frame and scaling");
            return new CrystalRecordPicture(new ReportRectangle(left, top, width, height), binding.Name,
                binding.Width, binding.Height, _resources.Allowance);
        }
        var (ordinal, classicReference) = ReadPictureReference(records.ReadRecord(0x00bd, Schema));
        Require(records.ReadRecord(0x00b0, Schema).Remaining == 0, "Embedded picture reference");

        var (bytes, image) = _resources.ReadPicture(ordinal);
        if (repositorySnapshot || !classicReference || scaleX != 1000 || scaleY != 1000) {
            Require(MatchesPictureScale(width, image.Width, image.DpiX, scaleX)
                && MatchesPictureScale(height, image.Height, image.DpiY, scaleY), "Embedded picture size and scaling");
        }
        return new ReportImageItem(new ReportRectangle(left, top, width, height), bytes) {
            IsRepositorySnapshot = repositorySnapshot,
            Hyperlink = navigation.Hyperlink,
            ToolTip = navigation.ToolTip
        };
    }

    // The stored frame already includes scaling. Allow rounding to a twip and a thousandth of the original size.
    private static bool MatchesPictureScale(double points, int pixels, double dpi, int scale) {
        double original = pixels * 72d / dpi;
        return Math.Abs(points - original * scale / 1000) <= 0.025 + original / 2000;
    }

    private (double Width, double Height) ReadObjectSize(CrystalRecordReader geometry, bool drawing = false) =>
        ReadObjectSize(geometry, out _, drawing: drawing);

    private (double Width, double Height) ReadObjectSize(CrystalRecordReader geometry, out bool repositorySnapshot,
        RepositoryReferenceKind repositoryKind = RepositoryReferenceKind.None, bool drawing = false) {
        double width = Points(geometry.ReadInt32());
        double height = Points(drawing ? geometry.ReadSignedInt32() : geometry.ReadInt32());
        for (int i = 0; i < 4; i++) Require(geometry.ReadWideNarrow() == 0, "Extended object bounds");
        ReadString(geometry);
        var definition = ReadGeometryDefinition(geometry);
        Require(!drawing || definition.Remaining == 0, "Embedded drawing definition");
        string repository = ReadString(geometry);
        repositorySnapshot = repository.Length != 0;
        if (repositorySnapshot) {
            Require(definition.Remaining == 0 && ReadRepositoryReference(geometry, repository, repositoryKind),
                "Repository-linked object");
        }
        return (width, height);
    }

    internal static CrystalRecordReader ReadGeometryDefinition(CrystalRecordReader geometry) {
        Require(geometry.ReadSignedInt32() == -1, "Linked object metadata");
        Require(geometry.ReadRecord(0x0151, Schema).Remaining == 0, "Embedded object definition");
        return geometry.ReadRecord(0x0165, Schema);
    }

    private static (double Left, double Top) ReadObjectPosition(CrystalRecordReader records) {
        var position = records.ReadRecord(0x00be, Schema);
        double left = Points(position.ReadWideNarrow());
        double top = Points(position.ReadWideNarrow());
        Require(position.Remaining == 0, "Object position");
        return (left, top);
    }

    private static readonly byte[] AnchoredObjectFormatTail = [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0];

    // Text and field objects end with the options of a picture, which do not apply to them.
    internal static bool HasPlainObjectTail(CrystalRecordReader format) =>
        format.Remaining == FitToBoxObjectFormatTail.Length ? format.Matches(FitToBoxObjectFormatTail)
            : format.Consume(AnchoredObjectFormatTail) && (format.Remaining == 0 || format.Matches([0, 0]));

    private (double Width, double Height) ReadDrawingSize(CrystalRecordReader geometry, bool allowLegacyShortGeometry) =>
        ReadDrawingSize(geometry, allowLegacyShortGeometry, out _);

    private (double Width, double Height) ReadDrawingSize(CrystalRecordReader geometry, bool allowLegacyShortGeometry, out bool legacyShortGeometry) {
        var size = ReadObjectSize(geometry, drawing: true);
        legacyShortGeometry = allowLegacyShortGeometry && size.Width > 0 && geometry.Remaining == 13;
        bool shortGeometry = (size is (0, > 0) && geometry.Remaining == 13) || legacyShortGeometry;
        ReadDrawingTail(geometry, shortGeometry);
        return size;
    }

    private (ReportExpression, CrystalSavedFieldType, string?) ResolvePrintField((string Name, int Pool, int Index) field,
        ushort bandType) {
        var calendarField = GetCalendarField(field);
        switch (field.Pool) {
            case 0:
                Require(field.Index < _fields.Count, "Unresolved record field");
                var detail = _fields[field.Index];
                Require(detail.Name == field.Name, "Conflicting qualified field name");
                if (detail.Type == CrystalSavedFieldType.Memo) {
                    Require(_procedureGroups && bandType == 0x0095 && field.Index == 1, "Native memo field layout");
                    return (new CrystalStaticExpression(field.Name, detail.Name), CrystalSavedFieldType.String, null);
                }
                Require(detail.Type != CrystalSavedFieldType.Picture, "Database picture in a text object");
                if (bandType is 0x0097 or 0x0099 && detail.Type == CrystalSavedFieldType.String
                    && _currentGroup?.Field == detail.Name) {
                    return (GroupKeyExpression(field.Name), detail.Type, null);
                }
                Require(BindRecordScope(bandType), "Unresolved record field");
                return (new CrystalStaticExpression(field.Name, detail.Name), detail.Type, null);
            case 1:
                if (!_computedFields.TryGetValue(field.Index, out var calculation) || field.Name != "@" + calculation.Name) {
                    throw Unsupported("Unqualified calculated field or scope.");
                }
                if (calculation.Expression is not { } expression) {
                    throw Unsupported(calculation.UnavailableReason ?? "Unqualified or empty calculated field.");
                }
                if (expression is CrystalSharedNumberExpression shared) {
                    Require(bandType == (shared.Role switch {
                        SharedNumberRole.Reset => 0x008d,
                        SharedNumberRole.Total => 0x008f,
                        _ => 0x0095
                    }), "Shared number section");
                    return (expression, calculation.Type, null);
                }
                Require(calculation.Type != CrystalSavedFieldType.Boolean, "Native Boolean field display");
                Require(expression is not CrystalDeclarativeFormula { UsesAdjacentRecords: true } || bandType == 0x0095,
                    "Adjacent-record formula outside detail");
                Require(expression is not CrystalDeclarativeFormula { UsesPrintNumberCapture: true } || bandType == 0x0095,
                    "Print number capture outside detail");
                Require(expression is not CrystalDeclarativeFormula { UsesGroupSummary: true } || bandType is 0x0097 or 0x0099,
                    "Scoped formula outside its group");
                Require(expression is not CrystalDeclarativeFormula { UsesReportSummary: true } || bandType is 0x008d or 0x008f or 0x0097 or 0x0099,
                    "Scoped formula outside report or group sections");
                if (bandType is 0x0097 or 0x0099 && _dataset.Execution?.Group is { NumericKey: not null } group
                    && group.Field == field.Name) {
                    return (new CrystalStaticExpression(expression.Source, scope => scope.NumericGroupKey,
                        definition: new ReportExpressionDefinition.NumericGroupKey()), calculation.Type, null);
                }
                if (bandType is 0x0097 or 0x0099 && _dataset.Execution?.Group is { IsCalendarMonth: true } month
                    && expression.Definition is ReportExpressionDefinition.MonthText { Input: ReportExpressionDefinition.FormulaField monthField }
                    && monthField.Name == month.Field) {
                    return (new CrystalStaticExpression(expression.Source, scope =>
                        CrystalDeclarativeFormula.FormatMonth(ReportScope.Field(scope.Rows.FirstOrDefault(), monthField.Name), scope),
                        definition: expression.Definition), calculation.Type, null);
                }
                if (expression.Definition is not ReportExpressionDefinition.Literal &&
                    expression is not CrystalDeclarativeFormula { RequiresDetailRows: false } && !BindRecordScope(bandType)) {
                    throw Unsupported("Unqualified calculated field or scope.");
                }
                if (expression is CrystalDeclarativeFormula bound) {
                    Require((bound.PrintUsage & CrystalDeclarativeFormula.PrintFields.GroupContext) == 0
                        || bandType is 0x0097 or 0x0099 or 0x0095 && _dataset.Execution?.Group is { Child: null },
                        "Group position outside a single group");
                    _hasContinuationFormula |= bandType == 0x0097
                        && (bound.PrintUsage & CrystalDeclarativeFormula.PrintFields.RepeatedHeader) != 0;
                    _requiresPrintDate |= (bound.PrintUsage & CrystalDeclarativeFormula.PrintFields.PrintDate) != 0;
                    _requiresDataRefresh |= (bound.PrintUsage & CrystalDeclarativeFormula.PrintFields.DataRefresh) != 0;
                }
                if (expression is CrystalDeclarativeFormula { DependsOnPage: true } pageFormula) {
                    Require(bandType is 0x008d or 0x0091 or 0x0093
                        || (bandType == 0x0095 && !_subreport && !pageFormula.RequiresDetailRows
                            && calculation.Type == CrystalSavedFieldType.String), "Page formula outside supported print scope");
                    _requiresPageScope = true;
                    if (pageFormula.RequiresPageCount) {
                        _reportHeaderRequiresPageCount |= bandType == 0x008d;
                        _headerRequiresPageCount |= bandType == 0x0091;
                        _footerRequiresPageCount |= bandType == 0x0093;
                    }
                }
                return (expression, calculation.Type, null);
            case 2:
                return ReadSummaryField(field, bandType);
            case 3 when calendarField == CalendarField.PrintDate && bandType is 0x008d or 0x0091 or 0x0093:
                _requiresPrintDate = true;
                return (new CrystalStaticExpression(field.Name, scope => PrintDate(scope),
                    definition: new ReportExpressionDefinition.PrintDate(AsText: false)),
                    CrystalSavedFieldType.DateTime, "d");
            case 3 when calendarField == CalendarField.ModificationDate && bandType is 0x008d or 0x0091:
                DateTime modified = _resources.ReadModificationDate();
                return (new CrystalStaticExpression(field.Name, _ => modified,
                    definition: new ReportExpressionDefinition.CalendarDate(modified)), CrystalSavedFieldType.DateTime, "d");
            case 3 when bandType == 0x0091 && calendarField is CalendarField.DataDate or CalendarField.DataTime:
                bool timeOnly = calendarField == CalendarField.DataTime;
                return (new CrystalStaticExpression(field.Name, scope => ReadDataRefreshValue(scope, timeOnly),
                    definition: new ReportExpressionDefinition.DataRefresh(AsTime: timeOnly)),
                    timeOnly ? CrystalSavedFieldType.DateTime : CrystalSavedFieldType.Date, timeOnly ? null : "d");
            case 3 when field is ("Report Title", 3, 6) && bandType is 0x008d or 0x0091:
                return (BindReportMetadataText(_resources.ReadTitle(), "crystal-report-title"), CrystalSavedFieldType.String, null);
            case 3 when field is ("Report Comments", 3, 7) && bandType == 0x008d:
                return (BindReportMetadataText(_resources.ReadComments(), "crystal-report-comments"), CrystalSavedFieldType.String, null);
            case 3 when IsXiPageFooterNumber(field, bandType) || (field is ("Page Number", 3, 17)
                && (bandType is 0x0091 or 0x0093 || (bandType == 0x008f && _embeddedBand is null))):
                _requiresPageScope |= bandType != 0x008f;
                return (new CrystalStaticExpression(field.Name, scope => scope.PageNumber, dependsOnPage: true,
                    definition: new ReportExpressionDefinition.PageNumber(IncludeTotal: false)), CrystalSavedFieldType.Int32, null);
            case 3 when field is ("Page N of M", 3, 16) && bandType is 0x008d or 0x0091 or 0x0093:
                return (BindPageTotal(bandType), CrystalSavedFieldType.String, null);
            case 5 when _procedureGroups && bandType == 0x008d && field.Index is >= 2 and <= 4:
                var input = _parameters[field.Index];
                Require(field.Name == "?" + input.Name, "Procedure report display parameter");
                return (new CrystalStaticExpression(field.Name, scope => scope.Parameter<string>(input.Name),
                    definition: new ReportExpressionDefinition.TextParameter(input.Name)), CrystalSavedFieldType.String, null);
            case 4 when _procedureGroups && ((bandType == 0x0091 && field.Index == 0) || (bandType == 0x0095 && field.Index == 1)):
                Require(field.Name == CrystalReportProgram.GroupLabel(field.Index + 1) + " Name"
                    && BindRecordScope(bandType), "Procedure group name binding");
                // Both groups use the same ordinal text identity. The page header
                // sees the first printed row, and a detail sees its own record.
                return (new CrystalStaticExpression(field.Name, _fields[0].Name), CrystalSavedFieldType.String, null);
            case 4 when IsGroupNameField(field, bandType):
                Require(_dataset.Execution?.Group?.IsCalendarMonth != true, "Calendar month group name presentation");
                if (_currentGroup?.IsCalendarWeek == true) {
                    return (new CrystalStaticExpression(field.Name, scope => {
                        if (scope.GroupKey == string.Empty) return string.Empty;
                        if (!DateTime.TryParseExact(scope.GroupKey, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture,
                            System.Globalization.DateTimeStyles.None, out var sunday)) throw Unsupported("Missing weekly group date");
                        return ReportScope.FormatDate(sunday, "d", scope.Culture, field.Name);
                    }), CrystalSavedFieldType.String, null);
                }
                return (GroupKeyExpression(field.Name), CrystalSavedFieldType.String, null);
            case 9:
                Require((uint)field.Index < (uint)_runningSums.Count, "Unresolved running sum scope");
                var runningSum = _runningSums[field.Index];
                Require(field.Name == runningSum.Expression.Source, "Conflicting running sum name");
                if (bandType is 0x0097 or 0x0099 && _currentGroup is not null) {
                    return (new ReportRunningSum.GroupValue(runningSum.Expression, bandType == 0x0097), runningSum.Type, null);
                }
                Require(BindRecordScope(bandType), "Unresolved running sum scope");
                return (runningSum.Expression, runningSum.Type, null);
            case 10 when bandType == 0x0095 && _sqlDayDifferences.TryGetValue(field.Index, out var difference):
                Require(field.Name == difference.Source && BindRecordScope(bandType), "Unresolved date difference");
                return (difference, CrystalSavedFieldType.Int32, null);
            case 5:
                return (BindParameterValue(field, out var parameterType), parameterType, null);
            default:
                throw Unsupported("Unqualified print field or scope");
        }
    }

    private ReportExpression BindParameterValue((string Name, int Pool, int Index) field, out CrystalSavedFieldType type) {
        Require((uint)field.Index < (uint)_parameters.Count, "Unresolved report parameter");
        var parameter = _parameters[field.Index];
        Require(field.Name == "?" + parameter.Name, "Conflicting report parameter name");
        Require(!parameter.AllowsRange && !parameter.AllowsMultipleValues, "Displayed list or range parameter");
        type = parameter.ValueType == typeof(string) ? CrystalSavedFieldType.String
            : parameter.ValueType == typeof(bool) ? CrystalSavedFieldType.Boolean
            : parameter.ValueType == typeof(double) ? CrystalSavedFieldType.Number
            : throw Unsupported("Displayed date parameter");
        return new CrystalStaticExpression(field.Name, scope => scope.ParameterValue(parameter.Name),
            definition: type == CrystalSavedFieldType.String ? new ReportExpressionDefinition.TextParameter(parameter.Name) : null);
    }

    // The stored code selects one of five fixed pairs of words.
    private static CrystalStaticExpression DisplayBoolean(ReportExpression value, int style) {
        var (shownTrue, shownFalse) = style switch {
            0 => ("True", "False"),
            1 => ("T", "F"),
            2 => ("Yes", "No"),
            3 => ("Y", "N"),
            4 => ("1", "0"),
            _ => throw Unsupported("Yes or no display format")
        };
        return new CrystalStaticExpression(value.Source, scope => value.Evaluate(scope, CancellationToken.None) switch {
            true => shownTrue,
            false => shownFalse,
            _ => null
        });
    }

    private (ReportExpression Expression, CrystalSavedFieldType Type, string? Format) ReadSummaryField(
        (string Name, int Pool, int Index) field, ushort bandType) {
        Require(_sums.TryGetValue(field.Index, out var summary) && bandType != 0x0095, "Unresolved summary scope");
        Require(!summary!.InGroup || (bandType is 0x0097 or 0x0099 && summary.GroupLevel == _groupAreaCount + 1), "Unresolved group summary scope");
        Require(field.Name == CrystalReportProgram.SummaryName(summary), "Conflicting summary field name");
        if (summary.AsPercentageOfReport) {
            return (new CrystalStaticExpression(field.Name, scope => scope.GroupPercentageOfReport(summary.Field, field.Index),
                definition: new ReportExpressionDefinition.GroupPercentageOfReport(summary.Field)),
                CrystalSavedFieldType.Number, GroupPercentageFormat);
        }

        ReportExpressionDefinition? definition;
        if (summary.Operation == ReportSummaryOperation.Sum && !summary.SumIntegerAsNumber
            && (summary.Calculation is null || !summary.InGroup)) {
            definition = summary.Calculation is { } input ? ReportNumericSum.DescribeDatasetSum(DatasetName, input)
                : new ReportExpressionDefinition.Sum(summary.Field, summary.InGroup);
        } else {
            var operand = summary.Calculation is { } input ? input.Definition : new ReportExpressionDefinition.Field(summary.Field);
            definition = operand is null ? null : new ReportExpressionDefinition.RecordAggregate(summary.Operation, operand,
                summary.InGroup, summary.Calculation is not null, summary.SumIntegerAsNumber);
        }
        var type = summary.Operation is ReportSummaryOperation.Count or ReportSummaryOperation.DistinctCount ? CrystalSavedFieldType.Int32
            : summary.Calculation is not null || summary.SumIntegerAsNumber ? CrystalSavedFieldType.Number
            : _fields.Single(item => item.Name == summary.Field).Type;
        var expression = new CrystalStaticExpression(field.Name,
            scope => summary.InGroup ? scope.GroupSummary(field.Index) : scope.RecordSummary(DatasetName, field.Index), definition: definition);
        return (expression, type, null);
    }

    private CrystalStaticExpression BindReportMetadataText(string value, string location) {
        if (value.Length > _remainingCharacters) {
            throw OfficeInspectionLimit.Exceeded(location, nameof(_limits.MaxTextCharacters), _limits.MaxTextCharacters);
        }
        _remainingCharacters -= value.Length;
        return new CrystalStaticExpression(value);
    }

    private static CrystalStaticExpression GroupKeyExpression(string source) =>
        new(source, scope => scope.GroupKey ?? throw Unsupported("Missing group name"),
            definition: new ReportExpressionDefinition.GroupKey());

    private bool IsGroupNameField((string Name, int Pool, int Index) field, ushort bandType) =>
        bandType is 0x0097 or 0x0099 && field.Pool == 4 && field.Index == _groupAreaCount &&
        field.Name == CrystalReportProgram.GroupLabel(_groupAreaCount + 1) + " Name";

    private bool IsXiPageFooterNumber((string Name, int Pool, int Index) field, ushort bandType) =>
        _isVersionEleven && !_subreport && bandType == 0x0093 && field is ("Page Number", 3, 9);

    internal static System.DateTime PrintDate(ReportScope scope) =>
        scope.PrintDate ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", "Print Date",
            "Supply the print date in the report run options.");

    private ReportExpression BindDetailPrintProgram((string Name, int Pool, int Index) field, ushort bandType, ObjectVisibility visibility) {
        Require(_placedPrintCounter is null && bandType == 0x0095 && !visibility.Suppressed && visibility.Condition is null
            && field.Name == "@" + _computedFields[field.Index].Name, "Print-time counter field placement");
        _placedPrintCounter = field.Index;
        return _computedFields[field.Index].PrintProgram!;
    }

    internal static DateTimeOffset DataRefresh(ReportScope scope) =>
        scope.RefreshedAt ?? throw new ReportException("REPORT_DATA_REFRESH_MISSING",
            nameof(ReportData.RefreshedAt), "Supply the data retrieval time and local offset in the report run options.");

    private static object ReadDataRefreshValue(ReportScope scope, bool timeOnly) {
        var refresh = DataRefresh(scope);
        if (timeOnly) return refresh.TimeOfDay;
        return refresh.Date;
    }
}
