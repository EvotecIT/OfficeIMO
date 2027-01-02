using System.Globalization;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Maps the observed classic report bands to the shared pagination model.</summary>
internal sealed partial class CrystalLayoutReader {
    internal const string DatasetName = "Records";
    private const ushort Schema = 0x0700;
    private readonly IReadOnlyList<CrystalDatabaseField> _fields;
    private readonly ReportDataset _dataset;
    private readonly bool _procedureGroups;
    private readonly IReadOnlyList<ReportParameter> _parameters;
    private readonly IReadOnlyDictionary<int, CrystalComputedField> _computedFields;
    private readonly IReadOnlyDictionary<int, CrystalStaticExpression> _sqlDayDifferences;
    private readonly HashSet<int> _orderedFields;
    private readonly IReadOnlyDictionary<int, CrystalPrintCondition> _printConditions;
    private readonly IReadOnlyDictionary<int, ReportRecordSummary> _sums;
    private readonly IReadOnlyList<CrystalCrossTabBinding> _crossTabs;
    private readonly IReadOnlyDictionary<int, ReportChartGrid> _chartGrids;
    private readonly IReadOnlyList<CrystalRunningSum> _runningSums;
    private readonly CrystalPrintResources _resources;
    private readonly LegacyImportLimits _limits;
    private readonly CancellationToken _token;
    private readonly bool _subreport;
    private readonly bool _isVersionTen;
    private readonly bool _isVersionEleven;
    private readonly bool _isVersionTwelve;
    private readonly bool _isVersionFourteen;
    private readonly ReportBandKind? _embeddedBand;
    private readonly CrystalPositionedSubreports? _positionedSubreports;
    private readonly Dictionary<ushort, List<ReportPositionedBandItem>> _bands = new();
    private readonly Dictionary<ushort, int> _authoredBandCounts = new();
    private readonly Dictionary<(ushort Type, int Index), int> _inBandDrawingAnchors = new();
    private readonly List<ReportSpanningBox> _spanningBoxes = new();
    private readonly List<ReportPageVerticalLine> _pageVerticalLines = new();
    private int _remainingCharacters;
    private int _remainingHighlightRules;
    private bool _requiresPageScope;
    private bool UsesLegacyPositionedLayout => _isVersionTen && (!_subreport || _embeddedBand == ReportBandKind.PageHeader);
    private bool _usesImpactTitle;
    private bool _usesCalibriDetails;
    private bool _usesLogicalSummaryFont;
    private bool _usesNumericClipping;
    private bool _usesAlternateAlignment;
    private bool _unassessedCrossTabOption;
    private bool _requiresPrintDate;
    private bool _requiresDataRefresh;
    private int? _placedPrintCounter;
    private int? _printColorOrdinal;
    private bool _printCounterInSuppressedObjects;
    private bool _requiresPageHeaderRecord;
    private bool _requiresGroupHeaderRecord;
    private bool _requiresPageFooterRecord;
    private bool _requiresReportFooterRecord;
    private double _inBandDrawingRight;
    private bool _footerRequiresPageCount;
    private bool _reportHeaderRequiresPageCount;
    private bool _headerRequiresPageCount;
    private int _groupAreaCount;
    private bool _hasGroupBands => _groupAreaCount > 0;
    private bool HasNestedBands => _dataset.Execution?.Group?.Child is not null;
    private ReportRecordGroup? _currentGroup;
    private bool _compactGroupBands;
    private readonly List<(bool RepeatHeader, bool KeepTogether)> _groupPagination = new();
    private bool KeepAnyGroupTogether => _groupPagination.Any(level => level.KeepTogether);
    private bool RepeatAnyGroupHeaders => _groupPagination.Any(level => level.RepeatHeader);
    private bool _hasContinuationFormula;
    private ReportPageBreak _betweenGroups;
    private ReportExpression? _groupBreakCondition;

    private CrystalLayoutReader(IReadOnlyList<CrystalDatabaseField> fields, CrystalCompiledDefinition compiled,
        CrystalPrintResources resources, LegacyImportLimits limits, CancellationToken token, bool subreport,
        CrystalPositionedSubreports? positionedSubreports, ReportBandKind? embeddedBand) {
        _fields = fields;
        _dataset = compiled.Dataset;
        _procedureGroups = compiled.HasProcedureGroups;
        _sharedNumber = compiled.SharedNumber is not null;
        _parameters = compiled.Parameters;
        _computedFields = compiled.ComputedFields;
        _sqlDayDifferences = compiled.SqlDayDifferences;
        _orderedFields = new HashSet<int>(_computedFields.Where(pair => pair.Value.PrintProgram is not null).Select(pair => pair.Key));
        _printConditions = compiled.PrintConditions;
        _sums = compiled.Summaries.ToDictionary(summary => summary.Index);
        _crossTabs = compiled.CrossTabs;
        _chartGrids = compiled.ChartGrids;
        _runningSums = compiled.RunningSums;
        Require(!compiled.IsVersionEleven || _dataset.Execution?.Group?.NumericKey is null, "XI integer group print sections");
        Require(!HasNestedBands || (compiled.IsVersionFourteen && _crossTabs.Count == 0), "Nested group print sections");
        Require(!compiled.HasTabularOnlyOptions, "Report options qualified only for tabular output");
        _resources = resources;
        _limits = limits;
        _token = token;
        _subreport = subreport;
        _isVersionTen = compiled.IsVersionTen;
        _isVersionEleven = compiled.IsVersionEleven;
        _isVersionTwelve = compiled.IsVersionTwelve;
        _isVersionFourteen = compiled.IsVersionFourteen;
        _embeddedBand = embeddedBand;
        _positionedSubreports = positionedSubreports;
        _remainingCharacters = limits.MaxTextCharacters;
        _remainingHighlightRules = limits.MaxItems;
    }

    internal static ReportDocument Read(byte[] data, IReadOnlyList<CrystalDatabaseField> fields, CrystalCompiledDefinition compiled,
        CrystalPrintResources resources, int defaultMarginTwips, LegacyImportLimits limits,
        CancellationToken cancellationToken, bool usePortablePrinterFonts = false, bool subreport = false,
        CrystalPositionedSubreports? positionedSubreports = null, ReportBandKind? embeddedBand = null,
        (int Width, int Height)? defaultPaperTwips = null) =>
        new CrystalLayoutReader(fields, compiled, resources, limits, cancellationToken, subreport, positionedSubreports, embeddedBand)
            .ReadLayout(data, defaultMarginTwips, usePortablePrinterFonts, compiled.VariableCount, defaultPaperTwips);

    private readonly bool _sharedNumber;
    private bool _substitutesDeviceFonts;

    private ReportDocument ReadLayout(byte[] data, int defaultMarginTwips, bool usePortablePrinterFonts, int variableCount,
        (int Width, int Height)? defaultPaperTwips) {
        var reader = new CrystalRecordReader(data);
        var margins = Array.Empty<int>();
        CrystalPageExtension pageSetup = default;
        int pageSetupCount = 0;
        bool mailingLabelSetup = false;
        bool letterPageRectangleSetup = false;
        bool matrixDefaultPaper = false;
        bool defaultPrinterPaper = false;
        int detailColumnDeclarations = 0;
        ReportDetailColumns? detailColumns = null;
        double hierarchyIndent = 0;
        int paperWidth = 0;
        int paperHeight = 0;
        int paperRectangleCount = 0;
        bool hasPaperRectangle = false;
        bool printerDirectory = false;
        bool standalonePaperExtension = false;
        bool standardPageSetup = false;
        bool explicitHalfInchMargins = false;
        bool explicitLetterPaper = false;
        CrystalPrinterSettings? printer = null;
        while (reader.Remaining != 0) {
            _token.ThrowIfCancellationRequested();
            var value = reader.ReadRecord(out ushort tag, out ushort? schema);
            if (schema != Schema && !(schema == 0x0701 && tag is 0x0029 or 0x0043 or 0x0044 or 0x0061 or 0x0062 or 0x007a)) {
                throw Unsupported($"Unsupported definition schema for record {tag:x4}.");
            }
            switch (tag) {
                case 0x0003:
                case 0x0005:
                    Require(!printerDirectory && !hasPaperRectangle, "Printer settings order");
                    printerDirectory = true;
                    printer = CrystalPrinterSettings.Read(value, reader, Require, ReadString, namedPrinter: tag == 0x0003);
                    _substitutesDeviceFonts = printer?.UsesDeviceFonts == true;
                    Require(!_substitutesDeviceFonts || usePortablePrinterFonts, "Printer device font substitution");
                    break;
                case 0x0066: // PageSetup
                    pageSetupCount++;
                    var setup = CrystalPageOptions.Read(value);
                    pageSetup = CrystalPageExtension.Read(value);
                    Require(setup.IsSupported(_isVersionEleven, _isVersionFourteen, _subreport), "Special page setup");
                    Require(setup.HasValidMargins && defaultMarginTwips >= 0, "Printer margins");
                    standardPageSetup = setup.IsStandard;
                    mailingLabelSetup |= setup.IsMailingLabel;
                    explicitHalfInchMargins = setup.HalfInch;
                    margins = [setup.Left ?? defaultMarginTwips, setup.Right ?? defaultMarginTwips,
                        setup.Top ?? defaultMarginTwips, setup.Bottom ?? defaultMarginTwips];
                    if (setup.Paper == 9) {
                        explicitLetterPaper = true;
                        Require(setup.AllDefault && (pageSetup.Is(CrystalPaperStyle.DefaultForm) ||
                            pageSetup.Length == 103 && pageSetup.Is(CrystalPaperStyle.Compact) ||
                            pageSetup.Is(CrystalPaperStyle.Weekly) && _dataset.Execution?.Group?.Child?.IsCalendarWeek == true),
                            "Special paper options");
                    }
                    if (setup.Mode == 6) {
                        bool compactMatrix = _isVersionEleven && !_subreport && pageSetup.Length == 93 && HasCalendarMatrix;
                        var expected = !compactMatrix ? CrystalPaperStyle.LetterRectangle
                            : _crossTabs[0].Definition.IsSimpleSum ? CrystalPaperStyle.Matrix : CrystalPaperStyle.GroupedMatrix;
                        Require(pageSetup.Is(expected), "Letter page-rectangle setup options");
                        matrixDefaultPaper |= compactMatrix;
                        letterPageRectangleSetup |= !compactMatrix;
                    }
                    Require(!setup.IsMailingLabel || pageSetup.Is(CrystalPaperStyle.Labels), "Mailing label page setup options");
                    defaultPrinterPaper = (UsesLegacyPositionedLayout || (_isVersionEleven && !_subreport))
                        && setup.Kind == 0 && setup.Mode == 4 && setup.AllDefault;
                    break;
                case 0x018e: // PaperRect
                    Require(printer is null || !hasPaperRectangle, "Multiple printer paper rectangles");
                    paperRectangleCount++;
                    paperWidth = value.ReadInt32();
                    paperHeight = value.ReadInt32();
                    hasPaperRectangle = true;
                    ReadUnsetReferences(value, 4);
                    Require(value.Remaining == 0 || value.ReadUInt16() == 1, "Paper options");
                    if (value.Remaining != 0 && printer is null && !_subreport) {
                        Require(_isVersionFourteen && !printerDirectory && value.Remaining is 2 or 4 && value.Matches(new byte[value.Remaining]),
                            "Paper options");
                        standalonePaperExtension = true;
                    } else if (value.Remaining != 0) {
                        Require(value.Remaining is 2 or 4 && value.Matches(new byte[value.Remaining]), "Paper options");
                    }
                    break;
                case 0x006c:
                    detailColumnDeclarations++;
                    if (ReadDetailColumns(value) is { } columns) detailColumns = columns;
                    break;
                case 0x0082:
                    Require(CrystalSectionProperties.IsPairBoundary(value), "Area pair settings");
                    ReadAreaPair(reader, 0x0083, 0x008d, 0x008f, areaKind: 2);
                    break;
                case 0x0084:
                    Require(CrystalSectionProperties.IsPairBoundary(value), "Area pair settings");
                    ReadAreaPair(reader, 0x0085, 0x0091, 0x0093, areaKind: 1);
                    break;
                case 0x0086:
                    Require(CrystalSectionProperties.IsPairBoundary(value), "Area pair settings");
                    ReadDetailArea(reader, pageSetupCount == 1 && paperRectangleCount == 1);
                    break;
                case 0x0088:
                    _compactGroupBands = _isVersionEleven && value.Remaining == 12;
                    _currentGroup = _hasGroupBands ? _currentGroup?.Child : _dataset.Execution?.Group;
                    Require((!_hasGroupBands || _currentGroup is not null) && (_compactGroupBands || value.Remaining == 24), "Multiple or unqualified group areas");
                    int repeatGroupHeader = value.ReadUInt16();
                    int keepTogether = value.ReadUInt16();
                    int indent = value.ReadSignedInt32();
                    if (_currentGroup?.ParentIdField is not null) {
                        Require(_isVersionFourteen && !_subreport && indent >= 0 && repeatGroupHeader == 0 && keepTogether == 0,
                            "Hierarchy group pagination");
                        hierarchyIndent = Points(indent);
                    } else {
                        Require(indent == 0, "Multiple or unqualified group areas");
                    }
                    Require(repeatGroupHeader is 0 or 1 && keepTogether is 0 or 1
                        && value.Consume([57, 81, 7, 0]) && (_compactGroupBands ? value.Remaining == 0
                            : value.Matches([0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255])), "Multiple or unqualified group areas");
                    _groupPagination.Add((repeatGroupHeader == 1, keepTogether == 1));
                    ReadAreaPair(reader, 0x0089, 0x0097, 0x0099, areaKind: 3, grouped: true);
                    _groupAreaCount++;
                    if (HasNestedBands) ValidateNestedGroupArea();
                    break;
                case 0x0116 when variableCount > 0:
                    // The data compiler already validated the variable declarations.
                    Require(value.ReadUInt16() == variableCount && value.Remaining == 0, "Report variable directory");
                    for (int i = 0; i < variableCount; i++) {
                        _token.ThrowIfCancellationRequested();
                        reader.ReadRecord(0x0118, Schema);
                    }
                    reader.ReadRecord(0x0117, Schema);
                    break;
                // Data rules already validated by CrystalReportProgram.
                case 0x0077: case 0x007f: case 0x0080: case CrystalSqlExpressionDeclaration.Tag: case 0x0160: case 0x016d: case 0x0170: case 0x0171:
                case 0x018b:
                case 0x0029 when schema == 0x0701:
                case 0x007a when schema == 0x0701:
                    break;
                // Definition framing, inert database descriptors, saved-data and authoring metadata.
                case 0x0001: case 0x0002: case 0x0043: case 0x0044: case 0x0061: case 0x0062:
                case 0x0064: case 0x0065: case 0x0067: case 0x006f: case 0x0070: case 0x0073: case 0x0078:
                case 0x0079: case 0x0108: case 0x0109: case 0x010f: case 0x0110: case 0x0114: case 0x0115:
                case 0x0166: case 0x0112:
                case 0x0116: case 0x0117: case 0x0142: case 0x015f: case 0x016a: case 0x016b:
                case 0x0178: case 0x0179: case 0x017a: case 0x017b: case 0x017c:
                case 0x0189: case 0x018a: case 0x018c: case 0x018f:
                    break;
                default:
                    throw Unsupported($"Crystal definition record {tag:x4} is outside the classic positioned-band profile.");
            }
        }

        // This profile stores its Letter rectangle separately. The setup byte alone
        // does not establish a paper size and must not override a driver or caller.
        Require(!explicitLetterPaper || (pageSetupCount == 1 && paperRectangleCount == 1 && !printerDirectory
            && paperWidth == 12240 && paperHeight == 15840), "Explicit Letter paper rectangle");
        Require(!standalonePaperExtension || (paperRectangleCount == 1 && pageSetupCount == 1),
            "Multiple or missing paper rectangles or page setups");
        Require(!HasNestedBands || (_currentGroup is { Child: null } && detailColumns is null), "Missing nested group bands");
        Require(mailingLabelSetup == detailColumns.HasValue, "Multi-column layout");
        if (mailingLabelSetup) {
            Require(detailColumnDeclarations == 1, "Multiple column declarations");
            Require(pageSetupCount == 1 && paperRectangleCount <= 1 && printer is null, "Mailing label paper setup");
            if (!hasPaperRectangle && defaultPaperTwips is { } supplied) (paperWidth, paperHeight) = supplied;
        }
        bool legacySetup = defaultPrinterPaper && (_isVersionEleven ? pageSetup.Is(CrystalPaperStyle.Eleven)
            : _embeddedBand == ReportBandKind.PageHeader ? pageSetup.Is(CrystalPaperStyle.LegacyEmbedded)
            : pageSetup.Style is CrystalPaperStyle.Legacy or CrystalPaperStyle.LegacyAlternate);
        if (defaultPrinterPaper && pageSetupCount == 1 && !hasPaperRectangle && printer is null
            && defaultPaperTwips is { } printerPaper) {
            Require(legacySetup, "Legacy default-printer page setup options");
            (paperWidth, paperHeight) = printerPaper;
        }
        if (matrixDefaultPaper) {
            Require(pageSetupCount == 1 && !hasPaperRectangle && printer is null && defaultPaperTwips is { Width: > 0, Height: > 0 },
                "Cross-tab default paper");
            (paperWidth, paperHeight) = defaultPaperTwips.GetValueOrDefault();
        }
        // Some v14 default printers store A4 in physical order. Only rotate the
        // measured sheet for the exact landscape setup whose authored rules agree.
        bool physicalLandscape = false;
        if (hasPaperRectangle && printer is { } device && !device.MatchesPaperRectangle(paperWidth, paperHeight)) {
            Require(_isVersionFourteen && !_subreport && standardPageSetup && pageSetupCount == 1
                && paperRectangleCount == 1 && explicitHalfInchMargins && HasNestedBands && _groupAreaCount == 7
                && device.IsPhysicalLandscapeA4(paperWidth, paperHeight)
                && HasLandscapeRules(Points((long)paperHeight - margins[0] - margins[1]))
                && pageSetup.Is(CrystalPaperStyle.NestedLandscape), "Device-specific printer layout");
            physicalLandscape = true;
            (paperWidth, paperHeight) = (paperHeight, paperWidth);
        }
        double width = Points(paperWidth);
        double height = Points(paperHeight);
        Require(!letterPageRectangleSetup ||
            (pageSetupCount == 1 && paperRectangleCount == 1 && printer is null
                && paperWidth == 12240 && paperHeight == 15840 && _crossTabs.Count == 1),
            "Letter page-rectangle setup");
        bool unassessedPrinterOption = false;
        bool unassessedPageSetup = false;
        if (printer is { } recordedPrinter) {
            Require(pageSetupCount == 1, "Multiple or missing printer page setups");
            // These exact group profiles share the alternate portrait A4 record. The stored rectangle still owns the page size.
            bool allowAlternateDefaultForm = _isVersionFourteen && !_subreport &&
                (_dataset.Execution?.Group is { IsCalendarMonth: true } ||
                    Bands(0x008d).SelectMany(band => band.Items).Any(item =>
                        item is ReportGroupedChartItem { ChartType: OfficeChartType.Pie or OfficeChartType.Doughnut }));
            unassessedPrinterOption = standardPageSetup && !_subreport && _crossTabs.Count == 0
                && paperRectangleCount == 1 && recordedPrinter.HasUnassessedCompactOption(pageSetup, _isVersionTwelve, _isVersionFourteen);
            bool ungroupedForm = _isVersionFourteen && !_subreport && standardPageSetup && paperRectangleCount == 1
                && _dataset.Execution?.Group is null && !_hasGroupBands && _crossTabs.Count == 0
                && _chartGrids.Count == 0 && (_positionedSubreports is null || _sharedNumber) && detailColumns is null;
            Require(physicalLandscape || unassessedPrinterOption || recordedPrinter.MatchesPageSetupTail(pageSetup, allowAlternateDefaultForm, ungroupedForm),
                "Printer page setup options");
        }
        Require(margins.Length == 4 && width > Points((long)margins[0] + margins[1])
            && height > Points((long)margins[2] + margins[3]), "Missing or invalid paper size");
        // The default printer may round the paper rectangle inward from the authored content edge.
        bool standaloneA4 = _isVersionFourteen && !_subreport && !printerDirectory && standardPageSetup
            && pageSetupCount == 1 && paperRectangleCount == 1 && CrystalPrinterSettings.MatchesPortraitA4(paperWidth, paperHeight);
        bool roundedDefaultForm = standaloneA4 && !standalonePaperExtension
            && pageSetup.Is(CrystalPaperStyle.DefaultForm);
        int allowance = roundedDefaultForm ? CrystalPrinterSettings.RoundingToleranceTwips : printer?.RightMarginOverlapTwips ?? 0;
        double rightMarginOverlap = Points(Math.Min(margins[1], allowance));
        double measurementWidth = width - Points((long)margins[0] + margins[1]) + rightMarginOverlap;
        ValidateInBandDrawings(measurementWidth);
        if (printer is null) {
            // A standalone sheet has no driver to validate its option block.
            // Check every nonempty block even when the rectangle has no extension.
            Require(pageSetupCount == 1 && paperRectangleCount <= 1, "Multiple paper rectangles or page setups");
            bool knownSetup = pageSetup.Style == CrystalPaperStyle.Absent || explicitLetterPaper || mailingLabelSetup
                || matrixDefaultPaper || letterPageRectangleSetup || legacySetup || roundedDefaultForm
                || standaloneA4 && pageSetup.Length == 103 && pageSetup.Is(CrystalPaperStyle.Compact);
            // The stored rectangle and margins define the sheet. Options without a known meaning are only reported.
            unassessedPageSetup = !knownSetup;
            Require(knownSetup || hasPaperRectangle, "Paper options");
        }
        var reportHeaders = Bands(0x008d);
        ValidateSpanningReportHeaderBoxes(reportHeaders, measurementWidth);
        var pageHeader = Bands(0x0091);
        foreach (var header in reportHeaders.Concat(pageHeader)) {
            Require(!header.UnderlaysFollowing || (_crossTabs.Count == 0 && _spanningBoxes.Count == 0 && _pageVerticalLines.Count == 0
                && detailColumns is null && !header.HasSectionSuppression && !header.UsesPageCount
                && !header.Items.OfType<ReportTextItem>().Any(item => item.Grows || item.UsesPageScope)), "Header underlay layout");
        }
        foreach (var header in pageHeader) {
            Require(!header.UnderlaysFollowing || (header.CanReserveHeight && header.Items.All(item =>
                item is ReportImageItem or ReportTextItem)), "Page header underlay objects");
        }
        if (_crossTabs.Count != 0) {
            Require(_positionedSubreports is null, "Combined cross-tab and linked subreport layout");
            Require(detailColumns is null, "Combined cross-tab and detail columns");
            Require(!_usesNumericClipping, "Combined cross-tab and numeric clipping");
            return MakeCrossTabLayout(width, height, margins, rightMarginOverlap, letterPageRectangleSetup,
                DescribePresentation(unassessedPrinterOption, unassessedPageSetup));
        }
        var details = Bands(0x0095);
        if (_sharedNumber) ValidateSharedNumberLayout();
        Require(_authoredBandCounts.TryGetValue(0x0095, out int authoredDetails) && authoredDetails > 0, "Missing or empty detail area");
        // Each group footer advances the page's last record even when its text is suppressed.
        bool footerOnlyGroups = _hasGroupBands && Bands(0x0097).Count == 0 && Bands(0x0099).Count == 1
            && !KeepAnyGroupTogether && !RepeatAnyGroupHeaders && _betweenGroups == ReportPageBreak.None;
        Require(details.Count != 0 || !_requiresPageFooterRecord || footerOnlyGroups,
            "Record-scoped page footer with suppressed details");
        bool detailPageText = details.Any(band => band.Items.OfType<ReportTextItem>().Any(item => item.DeferToDetailPage));
        Require(!detailPageText || (detailColumns is null && details.All(band => !band.SuppressesIfBlank)),
            "Detail page counters with multiple columns or blank suppression");
        if (detailColumns is { } labelColumns) ValidateMailingLabelBands(details, labelColumns, measurementWidth);
        bool hasPageSpanningFrame = _spanningBoxes.Any(box => box is not ReportHeaderSpanningBox);
        if (hasPageSpanningFrame) {
            Require(!_hasGroupBands && HasOneAuthoredBand(0x008d) && HasOneAuthoredBand(0x0091)
                && HasOneAuthoredBand(0x0095) && HasOneAuthoredBand(0x008f)
                && Bands(0x008d).Count == 1 && Bands(0x008f).Count == 1,
                "Spanning box section order or visibility");
        }
        if (_pageVerticalLines.Count != 0) {
            ValidateVerticalLineBands(reportHeaders, pageHeader, details);
        }
        Require(!_spanningBoxes.Any(box => box is not ReportHeaderSpanningBox
                && (HasSectionSuppression(box.StartBand) || HasSectionSuppression(box.EndBand)))
            && !_pageVerticalLines.Any(line => HasSectionSuppression(line.StartBand) || HasSectionSuppression(line.EndBand)
                || HasSectionSuppression(line.ReportFooterBand)), "Conditionally suppressed drawing anchors");
        var pageBands = new ReportPageBands(reportHeaders.Concat(pageHeader).ToArray(), pageHeader, Bands(0x0093),
            _requiresPageScope, _requiresPrintDate, _footerRequiresPageCount,
            FirstPageHeaderRequiresPageCount: _reportHeaderRequiresPageCount || _headerRequiresPageCount,
            HeaderRequiresPageCount: _headerRequiresPageCount) {
            HasDeferredDetailText = detailPageText,
            HeaderRecordDataset = _requiresPageHeaderRecord ? DatasetName : null,
            FooterRecordDataset = _requiresPageFooterRecord ? DatasetName : null,
            RequiresDataRefresh = _requiresDataRefresh
        };
        Require(!(_footerRequiresPageCount || _reportHeaderRequiresPageCount || _headerRequiresPageCount || details.Any(band => band.UsesPageCount))
            || (_betweenGroups != ReportPageBreak.BeforeBandAndRestartNumbering &&
                !Bands(0x0097).Any(band => band.RestartPageNumberAfter)),
            "Page totals with group numbering resets");
        Require(details.All(detail => detail.Rectangle.Height > 0) || (!_hasGroupBands && !hasPageSpanningFrame && _pageVerticalLines.Count == 0),
            "Zero-height detail section with grouped or anchored layout");
        Require(_printColorOrdinal is null || _printColorOrdinal == _placedPrintCounter, "Missing visible print-time counter field");
        Require(_placedPrintCounter is null || (!_printCounterInSuppressedObjects && !_hasGroupBands && HasOneAuthoredBand(0x0095) &&
            !details[0].HasSectionSuppression && !details[0].SuppressesIfBlank), "Print-time counter detail execution");
        Require(_hasGroupBands == (_dataset.Execution?.HasGroups == true), "Unmatched group areas");
        Require(!KeepAnyGroupTogether || !Bands(0x0097).Any(band => band.PageBreakBefore != ReportPageBreak.None),
            "Keep Group Together with a group section page break");
        var groupHeaders = Bands(0x0097);
        double? separatorContentBottom = null;
        if (_dataset.Execution?.Group?.ParentIdField is not null) {
            Require(_groupAreaCount == 1 && groupHeaders.Count == 1 && details.Count == 0 && detailColumns is null
                && Bands(0x0099).All(band => band.Items.Count == 0) && _betweenGroups == ReportPageBreak.None
                && groupHeaders[0] is { HasSectionSuppression: false, PageBreakBefore: ReportPageBreak.None,
                    RestartPageNumberAfter: false, SuppressesIfBlank: false, Background: null, BackgroundRgb: null }
                && groupHeaders[0].Items.All(item => item is ReportTextItem or CrystalRecordPicture or ReportHorizontalRule),
                "Hierarchy group bands");
            var rules = groupHeaders[0].Items.OfType<ReportHorizontalRule>().ToArray();
            if (rules.Length > 0) {
                var rule = rules[0];
                double bottom = groupHeaders[0].Items.Where(item => item is not ReportHorizontalRule)
                    .Select(item => item.Rectangle.Top + item.Rectangle.Height
                        + (item is ReportTextItem text ? text.Appearance.ShadowOffset : 0)).DefaultIfEmpty().Max();
                Require(rules.Length == 1 && rule.Rectangle.Left == 0
                    && Math.Abs(rule.Rectangle.Width - (width - Points((long)margins[0] + margins[1]))) <= Points(CrystalPrinterSettings.RoundingToleranceTwips)
                    && rule.Rectangle.Top - rule.Thickness / 2 >= bottom, "Hierarchy separator bounds");
                separatorContentBottom = bottom;
            }
        }
        Require(!_requiresGroupHeaderRecord || !(RepeatAnyGroupHeaders || HasNestedBands), "Repeating or nested first-record group header");
        Require(_embeddedBand is null || !HasNestedBands || !KeepAnyGroupTogether, "Keeping nested groups inside a subreport");
        Require(!RepeatAnyGroupHeaders || (_embeddedBand is null && groupHeaders.All(band => band.CanReserveHeight
            && band.PageBreakBefore == ReportPageBreak.None && !band.RestartPageNumberAfter && !band.UsesPageCount
            && !band.Items.OfType<ReportTextItem>().Any(item => item.UsesPageScope))), "Repeating group header layout");
        ReportItem detailBody = _hasGroupBands
            ? new ReportPositionedGroupItem(DatasetName, groupHeaders, details, Bands(0x0099), _betweenGroups) {
                HeaderUsesFirstRecord = _requiresGroupHeaderRecord,
                BreakCondition = _groupBreakCondition,
                HierarchyIndent = hierarchyIndent, HierarchySeparatorContentBottom = separatorContentBottom,
                Pagination = _groupPagination.ToArray(), HasContinuationFormula = _hasContinuationFormula
            }
            : details.Count == 1 && detailColumns is null ? details[0]
            : new ReportPositionedDetails(DatasetName, details) { Columns = detailColumns };
        var body = new List<ReportItem> { detailBody };
        double bodyHeight = detailBody.Rectangle.Height;
        var reportFooters = Bands(0x008f);
        foreach (var band in reportFooters) {
            Require(!band.EvaluateOnPlacementPage || (band.CanReserveHeight && !band.HasSectionSuppression && !band.UsesPageCount),
                "Page-number report footer must have a fixed visible band");
            Require(!band.PrintAtPageBottom || ReferenceEquals(band, reportFooters[reportFooters.Count - 1]),
                "Bottom-aligned report footer before another report footer");
            Require(!band.PrintAtPageBottom || (!hasPageSpanningFrame && _pageVerticalLines.Count == 0),
                "Bottom-aligned report footer with spanning drawings");
            Require(band.PageBreakBefore == ReportPageBreak.None || (!hasPageSpanningFrame && _pageVerticalLines.Count == 0),
                "Report footer page breaks with spanning drawings");
            body.Add(band.AtDesignTop(bodyHeight, _requiresReportFooterRecord ? DatasetName : null));
            bodyHeight += band.Rectangle.Height;
        }
        var section = new ReportSection(width, height, Points(margins[0]), Points(margins[2]), Points(margins[1]),
            Points(margins[3]), bodyHeight, body, pageBands, UseStandardFontMetrics: true,
            SpanningBoxes: _spanningBoxes.Count == 0 ? null : _spanningBoxes.ToArray()) {
            PageVerticalLines = _pageVerticalLines.Count == 0 ? null : _pageVerticalLines.ToArray(),
            RightMarginOverlap = rightMarginOverlap,
            PresentationDiagnostics = DescribePresentation(unassessedPrinterOption, unassessedPageSetup),
            PaginationDiagnostic = _usesNumericClipping ? new OfficeDiagnostic("CRYSTAL_PRINT_NUMERIC_CLIPPING",
                OfficeDiagnosticSeverity.Warning, "Fixed numeric fields use the output renderer's text metrics and clipping behavior.",
                "Report", lossKind: OfficeConversionLossKind.Approximation) : null
        };
        return new ReportDocument(ReportDocument.CrystalPositionedProfile, new[] { _dataset },
            new[] { section }, CultureInfo.GetCultureInfo("en-US"), parameters: _parameters) {
            PositionedSubreports = _positionedSubreports?.Compile(section, _dataset, _token),
            PageFontDiagnostic = DescribePageFontSubstitution()
        };
    }

    private IReadOnlyList<OfficeDiagnostic> DescribePresentation(bool unassessedPrinterOption, bool unassessedPageSetup) {
        if (!_usesAlternateAlignment && !_unassessedCrossTabOption && !unassessedPrinterOption && !unassessedPageSetup) return Array.Empty<OfficeDiagnostic>();
        var diagnostics = new List<OfficeDiagnostic>();
        if (unassessedPrinterOption) {
            diagnostics.Add(new OfficeDiagnostic("CRYSTAL_PRINT_PRINTER_OPTION", OfficeDiagnosticSeverity.Warning,
                "The layout uses the stored A4 rectangle and margins. The effect of one non-default printer setup field is unknown.",
                "Page setup", lossKind: OfficeConversionLossKind.Unassessed));
        }
        if (_unassessedCrossTabOption) {
            diagnostics.Add(new OfficeDiagnostic("CRYSTAL_PRINT_CROSSTAB_OPTION", OfficeDiagnosticSeverity.Warning,
                "The cross-tab uses the stored fields, sizes and styles. The meaning of one option of its rows or columns is unknown.",
                "Cross-tab", lossKind: OfficeConversionLossKind.Unassessed));
        }
        if (unassessedPageSetup) {
            diagnostics.Add(new OfficeDiagnostic("CRYSTAL_PRINT_PAGE_SETUP", OfficeDiagnosticSeverity.Warning,
                "The layout uses the stored paper size and margins. The meaning of other stored page setup options is unknown.",
                "Page setup", lossKind: OfficeConversionLossKind.Unassessed));
        }
        if (_usesAlternateAlignment) {
            diagnostics.Add(new OfficeDiagnostic("CRYSTAL_PRINT_GROUP_ALIGNMENT", OfficeDiagnosticSeverity.Warning,
                "A centered group calculation keeps its bounds and uses default vertical placement.",
                "Group footer", lossKind: OfficeConversionLossKind.Approximation));
        }
        return diagnostics;
    }

    private OfficeDiagnostic? DescribePageFontSubstitution() {
        (string? fontUse, string? location) = _usesLogicalSummaryFont
            ? ("the locale-dependent MS Shell Dlg summary font", "Summary fields") : (_usesImpactTitle, _usesCalibriDetails) switch {
            (true, true) => ("the authored Impact title and Calibri detail text", "Report"),
            (true, false) => ("the authored Impact title", "Report header"),
            (false, true) => ("the authored Calibri detail text", "Details"),
            _ => (null, null)
        };
        if (_substitutesDeviceFonts) {
            fontUse = fontUse is null ? "printer device fonts" : fontUse + " and printer device fonts";
            location = "Report";
        }
        return fontUse is null ? null : new OfficeDiagnostic("CRYSTAL_PRINT_FONT_SUBSTITUTION", OfficeDiagnosticSeverity.Warning,
            "Standard page rendering uses a substitute for " + fontUse + ".", location,
            lossKind: OfficeConversionLossKind.Approximation);
    }

    private bool HasLandscapeRules(double right) {
        bool ReachesMargin(ReportPositionedBandItem band) => band.Items.OfType<ReportHorizontalRule>()
            .Any(rule => Math.Abs(rule.Rectangle.Left + rule.Rectangle.Width - right) <= Points(CrystalPrinterSettings.RoundingToleranceTwips));
        return Bands(0x0091).Any(ReachesMargin) && Bands(0x0099).Count == _groupAreaCount && Bands(0x0099).All(ReachesMargin);
    }

    private IReadOnlyList<ReportPositionedBandItem> Bands(ushort tag) =>
        _bands.TryGetValue(tag, out var values) ? values : Array.Empty<ReportPositionedBandItem>();

    private bool HasSectionSuppression(int tag) => Bands((ushort)tag).Any(band => band.HasSectionSuppression || band.SuppressesIfBlank);

    private bool IsIntegerFieldGroup => _isVersionFourteen && !_subreport
        && _dataset.Execution?.Group is { NumericKey: CrystalStaticExpression, Child: null } group
        && _dataset.FieldTypes is { } fields && fields.TryGetValue(group.Field, out var type) && type == typeof(int);

    private bool BindRecordScope(ushort bandType) {
        switch (bandType) {
            case 0x008d:
            case 0x0091:
                _requiresPageHeaderRecord = true;
                return true;
            case 0x008f:
                _requiresReportFooterRecord = true;
                return true;
            case 0x0097 when IsIntegerFieldGroup && !RepeatAnyGroupHeaders:
                _requiresGroupHeaderRecord = true;
                return true;
            case 0x0093:
                _requiresPageFooterRecord = true;
                return true;
            default:
                return bandType == 0x0095;
        }
    }

    private bool HasOneAuthoredBand(ushort tag) => _authoredBandCounts.TryGetValue(tag, out int count) && count == 1;

    private string ReadString(CrystalRecordReader reader) => reader.ReadName(_limits.MaxTextCharacters, ref _remainingCharacters);

    private (string Name, int Pool, int Index) ReadFieldReference(CrystalRecordReader reader) =>
        (ReadString(reader), reader.ReadNarrow(), reader.ReadUInt16());

    private static void ReadUnsetReferences(CrystalRecordReader reader, int count, Func<CrystalRecordReader, string> readString) {
        for (int i = 0; i < count; i++)
            Require((readString(reader), reader.ReadNarrow(), reader.ReadUInt16()) == (string.Empty, 0, 0xffff), "Conditional formatting");
    }

    private void ReadUnsetReferences(CrystalRecordReader reader, int count) => ReadUnsetReferences(reader, count, ReadString);

    private static double Points(long twips) => twips / 20d;

    private static void Require(bool accepted, string feature) {
        if (!accepted) throw Unsupported(feature + " is outside the supported native report profile.");
    }

    private static ReportException Unsupported(string message) => new("CRYSTAL_PRINT_UNSUPPORTED", "Contents", message);
}
