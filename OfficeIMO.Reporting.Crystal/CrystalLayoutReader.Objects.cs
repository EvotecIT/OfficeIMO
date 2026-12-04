using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    private ReportItem? ReadObject(CrystalRecordReader records, ushort bandType) {
        var source = records.ReadRecord(out ushort tag, out ushort? schema);
        Require(schema == Schema && tag is 0x00a5 or 0x009f or 0x00aa or 0x00ac or 0x00af or CrystalCrossTabRecords.OpeningTag,
            "Unsupported band object");
        if (tag == CrystalCrossTabRecords.OpeningTag) {
            Require(bandType == 0x008d, "Cross-tab section");
            return ReadCrossTabItem(records, source);
        }
        if (tag == 0x00aa) return ReadLine(records, source, bandType);
        if (tag == 0x00ac) {
            ReadSpanningBox(records, source, bandType);
            return null;
        }
        if (tag == 0x00af) return ReadPicture(records, source);
        var geometry = source.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        var (left, top) = ReadObjectPosition(records);
        Require(width > 0 && height > 0, "Object geometry");
        int alignmentCode = ReadObjectFormat(records, out bool canGrow, out var visibility, conditionalField: tag == 0x009f);
        var alignment = TextAlignment(alignmentCode);
        var border = ReadTextBorder(records);

        var expressions = new List<ReportExpression>();
        string? numberFormat = null;
        PrintFont font;
        bool isFieldHeading = false;
        bool clipOverflow = false;
        int flowRunCount = 0;
        string? flowLabel = null;
        ReportCurrencyHighlights? highlights = null;
        ReportTextConditions? conditions = null;
        if (tag == 0x00a5) {
            source.Skip(8);
            Require(source.ReadUInt16() == 1, "Multiple text paragraphs");
            Require(source.ReadInt32() == 0, "Text object options");
            int heading = source.ReadUInt16();
            Require(heading is 0 or 1 && source.Remaining == 0, "Text heading options");
            var paragraph = records.ReadRecord(0x00c0, Schema);
            Require(paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0 && paragraph.ReadInt32() == 0, "Text paragraph indentation");
            int paragraphAlignment = paragraph.ReadNarrow();
            Require(paragraphAlignment is 1 or 2 or 3 && paragraph.ReadUInt16() == 0, "Styled text paragraph");
            int runCount = paragraph.ReadUInt16();
            Require(runCount is 1 or 2 or 4 && paragraph.ReadNarrow() == 0 && paragraph.ReadInt32() == 65536
                && (runCount == 1 || paragraph.Matches([0]))
                && (runCount != 4 || (bandType == 0x0093 && !canGrow)), "Styled text paragraph runs");
            if (alignmentCode == 0) alignment = TextAlignment(paragraphAlignment);
            expressions.Add(ReadLiteralRun(records, out font));
            if (runCount == 2) {
                expressions.Add(ReadPageNumberRun(records, bandType, font));
            } else if (runCount == 4) {
                ReadPageTotalRuns(records, font, expressions);
                flowRunCount = 2;
            } else {
                Require(!canGrow, "Growing text object");
            }
            records.ReadRecord(0x00c1, Schema);
            if (heading == 1) {
                var headingTarget = records.ReadRecord(0x0166, Schema);
                Require(ReadString(headingTarget).Length != 0 && headingTarget.Remaining == 0, "Field heading reference");
                isFieldHeading = true;
            }
            records.ReadRecord(0x00a6, Schema);
        } else {
            Require(!canGrow, "Growing field object");
            Require(source.TryReadFieldObjectReference(_limits.MaxTextCharacters, ref _remainingCharacters, out var field,
                out int highlightCount),
                "Conflicting field references or unsupported field overrides");
            var (expression, fieldType, explicitFormat) = ResolvePrintField(field, bandType);
            if (bandType == 0x0095) flowLabel = field.Name;
            font = ReadFont(records, conditionalField: true);
            conditions = BindTextConditions(visibility, font.ColorCondition, fieldType, bandType);
            Require(conditions?.SuppressIfZero != true || !expression.DependsOnPage, "Current-field suppression on a page counter");
            numberFormat = ReadFieldFormats(records, fieldType, explicitFormat, out bool requiresNonNegativeInteger);
            expressions.Add(requiresNonNegativeInteger ? new CrystalNonNegativeIntegerExpression(expression) : expression);
            clipOverflow = field.Pool == 0 && fieldType == CrystalSavedFieldType.String
                && alignment == ReportTextAlignment.Left && height < 2 * font.Size;
            if (fieldType is CrystalSavedFieldType.Int32 or CrystalSavedFieldType.Number or CrystalSavedFieldType.Currency
                && alignmentCode == 0) {
                alignment = ReportTextAlignment.NumericRight;
            }
            if (highlightCount != 0) {
                Require(fieldType == CrystalSavedFieldType.Currency, "Highlights on a non-currency field");
                Require(font.ColorCondition is null, "Combined conditional font and currency highlights");
                highlights = ReadHighlights(records, highlightCount);
            }
            Require(records.ReadRecord(0x00a0, Schema).Remaining == 0, "Field object boundary");
        }

        return new ReportTextItem(new ReportRectangle(left, top, width, height), expressions, font.Size,
            alignment, font.Bold, numberFormat, new ReportTextDecoration(font.Underline, border.Top, border.Bottom),
            isFieldHeading, new ReportTextAppearance(font.Italic, font.Color, border.Fill, border.Frame, border.Shadow) {
                FontFamily = font.Name
            }, clipOverflow: clipOverflow, flowRunCount: flowRunCount, flowLabel: flowLabel, currencyHighlights: highlights,
            conditions: conditions);
    }

    private ReportTextConditions? BindTextConditions(ObjectVisibility visibility, CrystalPrintCondition? color,
        CrystalSavedFieldType fieldType, ushort bandType) {
        var suppress = visibility.Condition;
        if (suppress is null && color is null && !visibility.Suppressed) return null;
        bool suppressIfZero = suppress?.SuppressesZero == true;
        Require(!suppressIfZero || fieldType is CrystalSavedFieldType.Currency or CrystalSavedFieldType.Number
            or CrystalSavedFieldType.Int16 or CrystalSavedFieldType.Int32, "Current-field suppression on a non-numeric field");
        Require((suppress?.Formula?.RequiresDetailRows != true && color?.Formula?.RequiresDetailRows != true) || BindRecordScope(bandType),
            "Conditional formatting record scope");
        return new ReportTextConditions(suppress?.Formula, color?.Formula, visibility.Suppressed, suppressIfZero);
    }

    private static ReportTextAlignment TextAlignment(int value) => value switch {
        2 => ReportTextAlignment.Center,
        3 => ReportTextAlignment.Right,
        _ => ReportTextAlignment.Left
    };

    private CrystalStaticExpression ReadLiteralRun(CrystalRecordReader records, out PrintFont font) {
        var text = records.ReadRecord(0x00c2, Schema);
        var expression = new CrystalStaticExpression(ReadString(text));
        Require(text.ReadInt32() == 0 && text.Remaining == 0, "Text character spacing");
        font = ReadFont(records);
        Require(records.ReadRecord(0x00c3, Schema).Remaining == 0, "Literal text boundary");
        return expression;
    }

    private void ReadEmbeddedRun(CrystalRecordReader records, PrintFont expectedFont, string name, byte fieldIndex,
        CrystalSavedFieldType type, string? format) {
        var field = records.ReadRecord(0x00c4, Schema);
        Require(ReadFieldReference(field) == (name, 3, (int)fieldIndex)
            && field.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, fieldIndex, 3]), "Embedded text field metadata");
        Require(ReadFont(records) == expectedFont, "Mixed embedded text styling");
        ReadFieldFormats(records, type, format, out _, embeddedTotalFooter: fieldIndex is 0 or 16);
        Require(records.ReadRecord(0x00c5, Schema).Remaining == 0, "Embedded text field boundary");
    }

    private ReportExpression ReadPageNumberRun(CrystalRecordReader records, ushort bandType, PrintFont font) {
        Require(bandType == 0x0093, "Embedded page number outside the footer");
        ReadEmbeddedRun(records, font, "Page Number", 17, CrystalSavedFieldType.Int32, "0");
        return ResolvePrintField(("Page Number", 3, 17), bandType).Item1;
    }

    private void ReadPageTotalRuns(CrystalRecordReader records, PrintFont font, List<ReportExpression> expressions) {
        ReadEmbeddedRun(records, font, "Print Date", 0, CrystalSavedFieldType.DateTime, "d");
        expressions.Add(new CrystalStaticExpression("Print Date", scope => PrintDate(scope).ToString("d", scope.Culture),
            definition: new ReportExpressionDefinition.PrintDate(AsText: true)));
        expressions.Add(ReadLiteralRun(records, out var separatorFont));
        Require(separatorFont == font, "Mixed embedded text styling");
        ReadEmbeddedRun(records, font, "Page N of M", 16, CrystalSavedFieldType.String, null);
        expressions.Add(new CrystalStaticExpression("Page N of M", scope => string.Format(scope.Culture,
            "Page {0} of {1}", scope.PageNumber,
            scope.PageCount ?? throw new ReportException("REPORT_PAGE_TOTAL_MISSING", "Footer", "The page count is not available.")),
            dependsOnPage: true, definition: new ReportExpressionDefinition.PageNumber(IncludeTotal: true)));
        _requiresPrintDate = true;
        _footerRequiresPageCount = true;
    }

    private ReportImageItem ReadPicture(CrystalRecordReader records, CrystalRecordReader source) {
        var picture = source.ReadRecord(0x00ae, Schema);
        var geometry = picture.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        var (left, top) = ReadObjectPosition(records);
        Require(width > 0 && height > 0 && picture.Matches([0, 0, 0, 0]) && source.Matches([0, 0, 0, 0]),
            "Embedded picture dimensions or options");
        Require(ReadObjectFormat(records, out bool canGrow) == 0 && !canGrow, "Embedded picture alignment");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        Require(border.Matches([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255,
            0, 0, 0, 20, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]), "Embedded picture border");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0, "Embedded picture conditions");
        var scale = records.ReadRecord(0x0009, Schema);
        Require(scale.Consume(new byte[8]) && scale.ReadInt32() == 1000 && scale.ReadInt32() == 1000
            && scale.Matches(new byte[16]), "Embedded picture scaling or crop");
        var embedding = records.ReadRecord(0x00bd, Schema);
        int ordinal = embedding.ReadInt32();
        Require(ordinal > 0 && embedding.Matches([0, 0, 0, 0, 0, 1])
            && records.ReadRecord(0x00b0, Schema).Remaining == 0, "Embedded picture reference");
        return new ReportImageItem(new ReportRectangle(left, top, width, height), _resources.ReadPicture(ordinal));
    }

    private (double Width, double Height) ReadObjectSize(CrystalRecordReader geometry, bool signedHeight = false) {
        double width = Points(geometry.ReadInt32());
        double height = Points(signedHeight ? geometry.ReadSignedInt32() : geometry.ReadInt32());
        for (int i = 0; i < 4; i++) Require(geometry.ReadWideNarrow() == 0, "Extended object bounds");
        ReadString(geometry);
        Require(geometry.ReadSignedInt32() == -1, "Linked object metadata");
        Require(geometry.ReadRecord(0x0151, Schema).Remaining == 0, "Embedded object definition");
        geometry.ReadRecord(0x0165, Schema);
        Require(ReadString(geometry).Length == 0, "Repository-linked object");
        return (width, height);
    }

    private static (double Left, double Top) ReadObjectPosition(CrystalRecordReader records) {
        var position = records.ReadRecord(0x00be, Schema);
        double left = Points(position.ReadWideNarrow());
        double top = Points(position.ReadWideNarrow());
        Require(position.Remaining == 0, "Object position");
        return (left, top);
    }

    private static readonly byte[] AnchoredObjectFormatTail = [0, 0, 0, 0, 0, 0, 0, 1, 0, 6, 0, 0, 0, 0, 0, 0];

    private ReportHorizontalRule? ReadLine(CrystalRecordReader records, CrystalRecordReader source, ushort bandType) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var geometry = drawing.ReadRecord(0x009e, Schema);
        var (width, height) = ReadDrawingSize(geometry);
        bool vertical = width == 0 && height > 0;
        Require(height == 0 || vertical, "Non-horizontal drawing line");
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double bottom = Points(drawing.ReadWideNarrow());
        var (left, top) = ReadObjectPosition(records);
        if (vertical) {
            Require(bandType == 0x0091 && endSection == 2 && right == left
                && drawing.Matches([0, 0]) && source.Matches([0, 0]), "Vertical line section reference or coordinates");
        } else {
            Require((bandType, endSection) is (0x0091, 1) or (0x0095, 2)
                && bottom == top && right > left && Math.Abs(right - left - width) < .001
                && drawing.Matches([0, 0]) && source.Matches([0, 1]), "Spanning or extended drawing line");
        }
        Require(ReadObjectFormat(records, out bool canGrow, vertical ? AnchoredObjectFormatTail : null,
            conditionCount: vertical ? 11 : 14) == 0 && !canGrow,
            "Drawing line options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        Require(border.Consume(vertical ? [1, 0, 0, 0] : [0, 0, 1, 0])
            && border.Consume([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255]), "Customized drawing line");
        int stroke = border.ReadInt32();
        Require(border.Matches([1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0]), "Extended drawing stroke");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ab, Schema).Remaining == 0, "Conditional drawing line");
        if (vertical) {
            Require(stroke > 0, "Vertical line stroke width");
            _pageVerticalLines.Add(new ReportPageVerticalLine(0x0091, 0x0095, 0x008f, left, top, bottom, Points(stroke)));
            return null;
        }
        return new ReportHorizontalRule(new ReportRectangle(left, top, width, 0), stroke == 0 ? 0.5 : Points(stroke));
    }

    private void ReadSpanningBox(CrystalRecordReader records, CrystalRecordReader source, ushort bandType) {
        var drawing = source.ReadRecord(0x00a9, Schema);
        var (width, designHeight) = ReadDrawingSize(drawing.ReadRecord(0x009e, Schema));
        int endSection = drawing.ReadUInt16();
        double right = Points(drawing.ReadWideNarrow());
        double endOffset = Points(drawing.ReadWideNarrow());
        var (left, startOffset) = ReadObjectPosition(records);
        // The qualified ungrouped sequence is report header, page header, details, report footer.
        Require(bandType == 0x008d && endSection == 3 && designHeight > 0 && right > left
            && Math.Abs(right - left - width) < .001 && drawing.Matches([0, 0]) && source.Matches([0, 1]),
            "Spanning box coordinates or section reference");
        Require(ReadObjectFormat(records, out bool canGrow, AnchoredObjectFormatTail) == 0
            && !canGrow, "Spanning box object options");
        var wrapper = records.ReadRecord(0x00ed, Schema);
        var border = wrapper.ReadRecord(0x00ec, Schema);
        Require(border.Consume([1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 255, 255, 255, 255]),
            "Spanning box fill or edge styles");
        int stroke = border.ReadInt32();
        Require(stroke > 0 && border.Matches([1, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]), "Spanning box border options");
        ReadUnsetReferences(wrapper, 11);
        Require(wrapper.Remaining == 0 && records.ReadRecord(0x00ad, Schema).Remaining == 0, "Conditional spanning box");
        _spanningBoxes.Add(new ReportSpanningBox(0x008d, 0x008f, left, right, startOffset, endOffset, Points(stroke)));
    }

    private (double Width, double Height) ReadDrawingSize(CrystalRecordReader geometry) {
        var size = ReadObjectSize(geometry, signedHeight: true);
        Require(geometry.Consume([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0]) &&
            (size is (0, > 0) ? geometry.Remaining == 0
                : geometry.Matches([255, 255, 255, 255, 255, 255, 255, 255])), "Drawing object metadata");
        return size;
    }

    private (ReportExpression, CrystalSavedFieldType, string?) ResolvePrintField((string Name, int Pool, int Index) field,
        ushort bandType) {
        switch (field.Pool) {
            case 0:
                Require(field.Index < _fields.Count && BindRecordScope(bandType), "Unresolved record field");
                var detail = _fields[field.Index];
                Require(detail.Name == field.Name, "Conflicting qualified field name");
                Require(detail.Type != CrystalSavedFieldType.Memo, "Native memo field layout");
                return (new CrystalStaticExpression(field.Name, detail.Name), detail.Type, null);
            case 1:
                if (!_computedFields.TryGetValue(field.Index, out var calculation) || field.Name != "@" + calculation.Name) {
                    throw Unsupported("Unqualified calculated field or scope.");
                }
                if (calculation.Expression is not { } expression) {
                    throw Unsupported(calculation.UnavailableReason ?? "Unqualified or empty calculated field.");
                }
                if (expression.Definition is not ReportExpressionDefinition.Literal &&
                    expression is not CrystalDeclarativeFormula { RequiresDetailRows: false } && !BindRecordScope(bandType)) {
                    throw Unsupported("Unqualified calculated field or scope.");
                }
                if (expression is CrystalDeclarativeFormula { DependsOnPage: true } pageFormula) {
                    Require(bandType is 0x008d or 0x0091 or 0x0093, "Page formula outside report header or page furniture");
                    _requiresPageScope = true;
                    if (pageFormula.RequiresPageCount) {
                        _reportHeaderRequiresPageCount |= bandType == 0x008d;
                        _headerRequiresPageCount |= bandType == 0x0091;
                        _footerRequiresPageCount |= bandType == 0x0093;
                    }
                }
                return (expression, calculation.Type, null);
            case 2:
                Require(_sums.TryGetValue(field.Index, out var sum) && bandType != 0x0095, "Unresolved summary scope");
                Require(field.Name == "Sum of " + sum!.Field, "Conflicting summary field name");
                if (sum!.Calculation is not null) {
                    return (new CrystalStaticExpression(field.Name, scope => scope.RecordSummary(DatasetName, field.Index)),
                        CrystalSavedFieldType.Number, null);
                }
                var summary = _fields.Single(item => item.Name == sum.Field);
                if (sum!.InGroup) {
                    Require(bandType is 0x0097 or 0x0099, "Unresolved group summary scope");
                    return (new CrystalStaticExpression(field.Name, scope => scope.GroupSummary(field.Index),
                        definition: new ReportExpressionDefinition.Sum(summary.Name, InGroup: true)), summary.Type, null);
                }
                return (new CrystalStaticExpression(field.Name, summary.Name, field.Index), summary.Type, null);
            case 3 when field is ("Print Date", 3, 0) && bandType is 0x008d or 0x0091 or 0x0093:
                _requiresPrintDate = true;
                return (new CrystalStaticExpression(field.Name, scope => PrintDate(scope),
                    definition: new ReportExpressionDefinition.PrintDate(AsText: false)),
                    CrystalSavedFieldType.DateTime, "d");
            case 3 when field is ("Report Title", 3, 6) && bandType == 0x008d:
                string title = _resources.ReadTitle();
                if (title.Length > _remainingCharacters) {
                    throw new OfficeInspectionResourceLimitException("crystal-report-title", nameof(_limits.MaxTextCharacters), _limits.MaxTextCharacters);
                }
                _remainingCharacters -= title.Length;
                return (new CrystalStaticExpression(title), CrystalSavedFieldType.String, null);
            case 3 when field is ("Page Number", 3, 17) && bandType is 0x0091 or 0x0093:
                _requiresPageScope = true;
                return (new CrystalStaticExpression(field.Name, scope => scope.PageNumber, dependsOnPage: true,
                    definition: new ReportExpressionDefinition.PageNumber(IncludeTotal: false)), CrystalSavedFieldType.Int32, "0");
            case 4 when field is ("Group #1 Name", 4, 0) && bandType is 0x0097 or 0x0099:
                return (new CrystalStaticExpression(field.Name, scope => scope.GroupKey
                    ?? throw Unsupported("Missing group name"), definition: new ReportExpressionDefinition.GroupKey()), CrystalSavedFieldType.String, null);
            case 9:
                Require(field.Index < _runningSums.Count && BindRecordScope(bandType), "Unresolved running sum scope");
                var runningSum = _runningSums[field.Index];
                Require(field.Name == runningSum.Expression.Source, "Conflicting running sum name");
                return (runningSum.Expression, runningSum.Type, null);
            default:
                throw Unsupported("Unqualified print field or scope");
        }
    }

    private static System.DateTime PrintDate(ReportScope scope) =>
        scope.PrintDate ?? throw new ReportException("REPORT_PRINT_DATE_MISSING", "Print Date",
            "Supply the print date in the report run options.");
}
