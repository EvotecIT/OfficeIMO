using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private bool _positionedHasTextLengthLimit;
    private bool _positionedConsumesContainerWhitespace;
    private bool _positionedUsesPrintDate;
    private bool _positionedCalculatedSumOrder;
    private bool _positionedFloatingSummaries;
    private bool _positionedFormatsDates;

    private enum PositionedScope { Report, Detail, Group, Page, PageFirstRecord, PageLastRecord, ReportLastRecord }

    private sealed record PositionedBinding(ReportDataset Dataset, IReadOnlyDictionary<string, string> Fields,
        IReadOnlyDictionary<string, string> Parameters, string? GroupName, string PrintDateName, string? DataRefreshName) {
        internal Dictionary<string, string> PageRecordFields { get; } = new(StringComparer.Ordinal);
        internal PositionedPageRecord PageRecord { get; } = new();
        internal bool HasPageRecordSources => PageRecordFields.Count != 0 || PageRecord.Name is not null;
        internal string? FooterRegion { get; init; }
        internal string? DetailRegion { get; init; }
    }

    private static string ReserveEnvironmentParameter(string preferred, HashSet<string> parameterNames) {
        if (parameterNames.Add(preferred)) return preferred;
        string fallback = "Crystal" + preferred;
        string candidate = fallback;
        int suffix = 1;
        while (!parameterNames.Add(candidate)) {
            candidate = fallback + suffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
            suffix++;
        }
        return candidate;
    }

    private string PositionedPrintDate(PositionedBinding binding) {
        _positionedUsesPrintDate = true;
        return $"Parameters!{binding.PrintDateName}.Value";
    }

    private XElement WritePositionedReport(ReportDocument definition) {
        const string location = "Crystal report";
        if (definition.Sections.Count != 1 || definition.Datasets.Count != 1 ||
            definition.Sections[0] is not { PageBands: { } pageBands, Items.Count: > 0 } section ||
            section.PageVerticalLines is { Count: > 0 } || section.SpanningBoxes?.Any(box => box is not ReportHeaderSpanningBox) == true) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location,
                "The Crystal report requires a single dataset and positioned section without drawings spanning the page body.");
        }
        var dataset = definition.Datasets[0];
        if (pageBands.Header.Any(item => item is ReportPositionedBandItem { UnderlaysFollowing: true })) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY", location,
                "A repeating page header cannot underlay detail rows in the editable report.");
        }
        if (section.Items.OfType<ReportCrossTabItem>().Any(item => item.FollowingPageHeader?.TrailingSpace is not null
            && item.Definition.ColumnGrouping != ReportCrossTabGrouping.CalendarMonth)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location,
                "This matrix requires per-record detail spacing after the final group of rows.");
        }
        if (dataset.Execution?.Group?.ParentIdField is not null) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location, "A recursive ID hierarchy requires a recursive tablix group.");
        }
        if (dataset.Execution?.Group?.Child is not null) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location, "Nested Crystal group bands require nested tablix members.");
        }
        _diagnostics.AddRange(section.PresentationDiagnostics);
        if (section.HasDetailColumns) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_DETAIL_COLUMNS", OfficeDiagnosticSeverity.Warning,
                "Editable RDL keeps the detail records in a single column and omits the original column and gutter settings.",
                "Details", lossKind: OfficeConversionLossKind.Omission));
        }
        RegisterName(dataset.Name, "Dataset");
        string source = _names.Add(RdlLocalBinding.SourceName) ? RdlLocalBinding.SourceName : AnonymousName("DataSource");
        var fields = AllocateAliases(dataset.Fields.Keys, "Field");
        var parameters = AllocateAliases(definition.Parameters.Select(parameter => parameter.Name), "Parameter");
        string? groupName = dataset.Execution?.HasGroups == true ? AnonymousName("Group") : null;
        var parameterNames = new HashSet<string>(parameters.Values, StringComparer.OrdinalIgnoreCase);
        string printDate = ReserveEnvironmentParameter("PrintDate", parameterNames);
        string? refresh = pageBands.RequiresDataRefresh || _packageChildren?.Values.Any(child => child.DataRefreshParameter is not null) == true
            ? ReserveEnvironmentParameter("RefreshedAt", parameterNames) : null;
        var binding = new PositionedBinding(dataset, fields, parameters, groupName, printDate, refresh);
        var chart = section.Items.OfType<ReportCrossTabChartItem>().FirstOrDefault();
        var matrix = section.Items.Count == (chart is null ? 1 : 2)
            ? section.Items.OfType<ReportCrossTabItem>().FirstOrDefault() : null;
        if (chart is not null && (matrix is null || chart.CrossTab != matrix.Definition
            || chart.Rectangle.Top + chart.Rectangle.Height > matrix.Rectangle.Top + .001
            || pageBands.Header.Count != 0 || pageBands.HeaderRecordDataset is not null
            || pageBands.FooterRecordDataset is not null || groupName is not null)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART", location,
                "The chart requires its matching cross-tab, with room above the matrix and no repeating or record-scoped headers.");
        }
        if (matrix is not null && dataset.Execution?.Sorts.Count > 0) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SORT", location,
                "A Crystal record sort has no qualified translation for this cross-tab.");
        }
        bool hasPageRecordBands = pageBands.HeaderRecordDataset is not null || pageBands.FooterRecordDataset is not null;
        var reportSection = hasPageRecordBands ? WritePositionedSection(section, pageBands, binding, matrix, chart) : null;
        var root = CreateRoot(definition);
        root.AddFirst(new XElement(_ns + "DataSources", RdlLocalBinding.CreateSource(_ns, source)),
            new XElement(_ns + "DataSets", WritePositionedDataset(binding, source)));
        reportSection ??= WritePositionedSection(section, pageBands, binding, matrix, chart);
        bool needsPrintDate = pageBands.RequiresPrintDate || _positionedUsesPrintDate;
        bool includePrintDate = needsPrintDate || _packageChildren?.Values.Any(child => child.PrintDateParameter is not null) == true;
        WritePositionedParameters(root, definition.Parameters, binding, includePrintDate,
            optionalPrintDate: !needsPrintDate, optionalRefresh: !pageBands.RequiresDataRefresh);
        if (_packageChild is { } packageChild) {
            WriteChildRuntimeParameters(root, packageChild, binding, parameterNames, includePrintDate);
            if (pageBands.FirstPageHeader.Count > 0 || section.Items.Count > 1) {
                WriteChildContext(root, reportSection, packageChild, source);
            }
        }
        if (_packageManifest is not null) {
            _packageManifest.AddFirst(new XElement("Report",
                includePrintDate ? new XAttribute("printDateParameter", binding.PrintDateName) : null,
                includePrintDate ? new XAttribute("printDateRequired", needsPrintDate) : null,
                binding.DataRefreshName is null ? null : new XAttribute("dataRefreshedAtParameter", binding.DataRefreshName),
                binding.DataRefreshName is null ? null : new XAttribute("dataRefreshedAtRequired", pageBands.RequiresDataRefresh),
                ManifestDataset(dataset, fields), definition.Parameters.Select(parameter => ManifestParameter(parameter, parameters[parameter.Name]))));
        }
        root.Add(new XElement(_ns + "ReportSections", reportSection));
        if (matrix is not null || _positionedConsumesContainerWhitespace) {
            root.Add(new XElement(_ns + "ConsumeContainerWhitespace", true));
        }
        if (_positionedImages.Count != 0) root.Add(new XElement(_ns + "EmbeddedImages", _positionedImages.Values));
        if (_positionedFormatsNumbers) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_NUMERIC_FORMAT", OfficeDiagnosticSeverity.Information,
                "The RDL renderer applies number and currency formats using the report and textbox language settings and its rounding rules. " +
                "The sign of a numeric zero can vary by runtime.",
                location, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (_positionedFormatsDates) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_DATE_FORMAT", OfficeDiagnosticSeverity.Information,
                "The RDL renderer formats date captions using its report language and calendar settings.",
                location, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (_positionedCalculatesNumbers) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_NUMERIC_RANGE", OfficeDiagnosticSeverity.Warning,
                "Supply numeric data whose calculated values and totals remain finite and within the original Crystal types. The RDL renderer handles overflow and non-finite values using its own rules.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }
        if (_positionedCalculatedSumOrder) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_CALCULATED_SUM_ORDER", OfficeDiagnosticSeverity.Information,
                "RDL totals use dataset order. The original Crystal sort or grouping can change a floating-point total.",
                location, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (_positionedFloatingSummaries) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SUMMARY_PRECISION", OfficeDiagnosticSeverity.Information,
                "RDL evaluates floating-point sums, averages and sample standard deviations using the destination engine's arithmetic. " +
                "Cancellation, rounding and the supported numeric range can affect the result.",
                location, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (_positionedGroupsText) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_TEXT_ENCODING", OfficeDiagnosticSeverity.Information,
                "Supply well-formed Unicode text in group and cross-tab axis fields. Unpaired UTF-16 surrogates can prevent rendering.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }
        if (binding.HasPageRecordSources) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_RECORDS", OfficeDiagnosticSeverity.Warning,
                "Page headers and footers take field values from the first or last detail record on each page produced by the RDL renderer. Changes in pagination or sort order can select different records. Renderers such as Excel may omit these values or show them only once.",
                location, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (_positionedHasTextLengthLimit) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_TEXT_LENGTH", OfficeDiagnosticSeverity.Warning,
                "Supply text within the original Crystal formula length limit. RDL expressions do not enforce that limit.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }
        _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGINATION", OfficeDiagnosticSeverity.Information,
            "The RDL renderer uses its own text metrics and pagination. Text in fixed or overlapping boxes may wrap, clip, or collide differently.",
            location, lossKind: OfficeConversionLossKind.Approximation));
        return root;
    }

    private XElement WritePositionedSection(ReportSection section, ReportPageBands pageBands, PositionedBinding binding,
        ReportCrossTabItem? matrix, ReportCrossTabChartItem? chart) {
        const string location = "Crystal section";
        double width = section.MeasurementWidth;
        double rightMargin = section.RightMargin - section.RightMarginOverlap;
        if (section.RightMarginOverlap > 0) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PRINTER_MARGIN", OfficeDiagnosticSeverity.Information,
                "The RDL right margin is reduced by the Crystal printer's printable allowance to retain the authored content positions and paper size.",
                location, lossKind: OfficeConversionLossKind.Approximation));
        }
        int headerCount = pageBands.FirstPageHeader.Count - pageBands.Header.Count;
        if (headerCount < 0 || !pageBands.FirstPageHeader.Skip(headerCount).SequenceEqual(pageBands.Header)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location,
                "The Crystal first page and repeating header bands cannot be separated for RDL pagination.");
        }
        var terminalFooter = section.Items[section.Items.Count - 1] is ReportPositionedBandItem { PrintAtPageBottom: true } footer
            ? footer : null;
        bool hasLastRecordFooters = section.Items.Skip(1).Any(item => item is ReportPositionedBandItem { UsesLastRecord: true });
        int firstPageBreak = 1 + section.Items.Skip(1).TakeWhile(item =>
            item is not ReportPositionedBandItem { PageBreakBefore: ReportPageBreak.BeforeBand }).Count();
        int nonTerminalCount = section.Items.Count - (terminalFooter is null ? 0 : 1);
        if (nonTerminalCount == 0 || section.Items.Take(nonTerminalCount)
            .Any(item => item is ReportPositionedBandItem { PrintAtPageBottom: true })) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location,
                "Bottom alignment requires a single terminal Crystal report footer after the report data.");
        }
        int endOfDetails = hasLastRecordFooters ? 1 : Math.Min(firstPageBreak, nonTerminalCount);
        bool hasDetachedFooters = endOfDetails < section.Items.Count;

        bool firstPageRecord = pageBands.HeaderRecordDataset is not null;
        bool lastPageRecord = pageBands.FooterRecordDataset is not null;
        bool hasDataRows = HasPositionedDataRows(section.Items[0]);
        bool headerUsesPageScope = pageBands.Header.OfType<ReportPositionedBandItem>()
            .Any(band => band.VisibilityDependsOnPage || band.Items.OfType<ReportTextItem>().Any(item => item.UsesPageScope));
        bool usePhysicalHeader = pageBands.Header.Count != 0 &&
            (firstPageRecord || lastPageRecord || headerUsesPageScope || !hasDataRows ||
                (hasDetachedFooters && headerCount == 0));
        double footerHeight = pageBands.Footer.Sum(BandHeight);
        double repeatingHeaderHeight = pageBands.Header.Sum(BandHeight);
        double physicalHeaderHeight = usePhysicalHeader ? repeatingHeaderHeight : 0;
        double bodyCapacity = section.Height - section.TopMargin - section.BottomMargin - footerHeight - physicalHeaderHeight;
        if (!(width > 0) || !(bodyCapacity > 0)) {
            throw new ReportException("RDL_EXPORT_SIZE", location, "The Crystal paper, margins and page bands leave no body area.");
        }
        if (terminalFooter is not null && BandHeight(terminalFooter) > bodyCapacity + .001) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT", "Report footer",
                "The Crystal report footer exceeds the usable RDL page body height.");
        }

        if (firstPageRecord || lastPageRecord) {
            RequirePageRecordLayout(section, pageBands, binding, width, bodyCapacity);
        }
        var physicalHeader = usePhysicalHeader
            ? WritePositionedPageBand("PageHeader", pageBands.Header, width, physicalHeaderHeight,
                binding, firstPageRecord ? PositionedScope.PageFirstRecord : PositionedScope.Page)
            : null;
        // Register page-record field sources before writing their detail text boxes.
        var recordFooter = lastPageRecord
            ? WritePositionedPageBand("PageFooter", pageBands.Footer, width, footerHeight, binding, PositionedScope.PageLastRecord)
            : null;

        AddPageRecordBandLosses(binding, usePhysicalHeader, headerCount, section.Items.Count);

        var prologueBands = pageBands.FirstPageHeader.Take(headerCount).ToArray();
        var (headerHeight, underlayBottom) = MeasureReportHeader(prologueBands);
        if (underlayBottom > 0 && usePhysicalHeader) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY_PAGE_HEADER", OfficeDiagnosticSeverity.Warning,
                "RDL draws the physical page header above the body. The report-header underlay moves below the physical header and loses any overlap with it.",
                "Report header", lossKind: OfficeConversionLossKind.Omission));
        }
        if (underlayBottom > bodyCapacity + .001) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY", "Report header",
                "The report header underlay exceeds the usable RDL page body height.");
        }
        if (prologueBands.OfType<ReportPositionedBandItem>().Any(band => band.Items.OfType<ReportChartItem>().Any())
            && headerHeight + repeatingHeaderHeight - physicalHeaderHeight > bodyCapacity + .001) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_CHART_SIZE", "Crystal grouped chart",
                "The chart and its authored header bands exceed the first printable page.");
        }
        var prologue = WriteBandStack(prologueBands, width, binding, PositionedScope.Report,
            WriteReportHeaderBoxes(prologueBands, section.SpanningBoxes, width));
        var (gauges, gaugeHeight) = WriteGroupedGauges(prologueBands, binding, headerHeight, bodyCapacity);
        headerHeight += gaugeHeight;
        var bodyBands = hasDetachedFooters ? section.Items.Take(endOfDetails).ToArray() : section.Items;
        var tablix = matrix is not null && pageBands.Header.Count == 0 && binding.GroupName is null
            ? WritePositionedMatrix(matrix, width, section.BodyHeight, headerHeight, binding)
            : WritePositionedTablix(bodyBands, usePhysicalHeader ? Array.Empty<ReportItem>() : pageBands.Header,
                width, headerHeight, binding, firstPageRecord);
        var bodyItems = new XElement(_ns + "ReportItems", prologue, gauges,
            chart is null ? null : WritePositionedChart(chart, binding, width, headerHeight, bodyCapacity), tablix.Element);
        double bodyHeight = headerHeight + tablix.Height;
        if (matrix?.FollowingPageHeader is { } following) {
            var header = WriteCrossTabPageHeader(following, binding, width, bodyHeight, bodyCapacity);
            bodyItems.Add(header.Element);
            bodyHeight += header.Height;
        }
        bool headerIsPartOfTablix = !usePhysicalHeader && pageBands.Header.Count != 0;
        if (hasDetachedFooters) {
            var (reportFooters, footerEnd) = WriteReportFooters(section.Items.Skip(endOfDetails), binding, width, bodyHeight,
                hasLastRecordFooters, bodyCapacity - (repeatingHeaderHeight - physicalHeaderHeight));
            bodyItems.Add(reportFooters);
            bodyHeight = footerEnd;
            AddReportFooterLosses(terminalFooter is not null, headerIsPartOfTablix, firstPageBreak < section.Items.Count);
        }
        if (underlayBottom > 0) {
            int zIndex = 0;
            foreach (var item in bodyItems.Elements()) item.SetElementValue(_ns + "ZIndex", zIndex++);
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SECTION_UNDERLAY", OfficeDiagnosticSeverity.Warning,
                "Overlapping report items retain their positions in the RDL definition. Renderers without overlap support can move them and change pagination.",
                "Report header", lossKind: OfficeConversionLossKind.Omission));
        }
        var body = new XElement(_ns + "Body", bodyItems.HasElements ? bodyItems : null,
            Size("Height", Math.Max(bodyHeight, underlayBottom), location));
        var page = new XElement(_ns + "Page", Size("PageWidth", section.Width, location, positive: true),
            Size("PageHeight", section.Height, location, positive: true), Size("LeftMargin", section.LeftMargin, location),
            Size("RightMargin", rightMargin, location), Size("TopMargin", section.TopMargin, location),
            Size("BottomMargin", section.BottomMargin, location));
        var physicalFooter = recordFooter ?? (pageBands.Footer.Count == 0 ? null
            : WritePositionedPageBand("PageFooter", pageBands.Footer, width, footerHeight, binding, PositionedScope.Page));
        page.AddFirst(physicalHeader, physicalFooter);
        return new XElement(_ns + "ReportSection", body, Size("Width", width, location, positive: true), page);
    }

    private void AddReportFooterLosses(bool terminal, bool headerIsPartOfTablix, bool startsNewPage) {
        if (terminal) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_FOOTER_PLACEMENT", OfficeDiagnosticSeverity.Warning,
                "The Crystal report footer follows the data in the RDL body. Its bottom-of-page anchor is omitted, so its vertical position and pagination can change.",
                "Report footer", lossKind: OfficeConversionLossKind.Omission));
        }
        if (headerIsPartOfTablix) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_FOOTER_PAGE_HEADER", OfficeDiagnosticSeverity.Warning,
                "A page containing only the report footer may omit the page header whose repetition belongs to the RDL tablix.",
                "Report footer", lossKind: OfficeConversionLossKind.Omission));
        }
        if (startsNewPage) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_FOOTER_PAGE_BREAK", OfficeDiagnosticSeverity.Information,
                "The RDL renderer can omit an otherwise empty first page before the report footer's explicit page break.",
                "Report footer", lossKind: OfficeConversionLossKind.Approximation));
        }
    }

    private void AddPageRecordBandLosses(PositionedBinding binding, bool physicalHeader, int titleCount, int bodyCount) {
        const string location = "Crystal page bands";
        if (physicalHeader && titleCount != 0) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_HEADER_ORDER", OfficeDiagnosticSeverity.Warning,
                "The RDL report title follows the physical page header on the first page. Crystal prints it before the page header.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }
        if (binding.HasPageRecordSources && (titleCount != 0 || bodyCount > 1)) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_RECORD_REPORT_BANDS", OfficeDiagnosticSeverity.Warning,
                "A page with only report-level bands has no RDL page-record source. Crystal can use the first selected or last placed record on such a page.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }
    }

    private static void RequirePageRecordLayout(ReportSection section, ReportPageBands bands, PositionedBinding binding,
        double width, double bodyCapacity) {
        bool supportsDetails = section.Items[0] switch {
            ReportPositionedBandItem detail => SupportsPageRecordDetail(detail),
            ReportPositionedDetails multiple => multiple.Dataset == binding.Dataset.Name &&
                multiple.Bands.Count != 0 && multiple.Bands.All(SupportsPageRecordDetail),
            _ => false
        };
        if ((bands.HeaderRecordDataset is not null && (bands.HeaderRecordDataset != binding.Dataset.Name || bands.Header.Count == 0)) ||
            (bands.FooterRecordDataset is not null && (bands.FooterRecordDataset != binding.Dataset.Name || bands.Footer.Count == 0)) ||
            bands.Header.Concat(bands.Footer).Any(item => item is not ReportPositionedBandItem { VisibilityDependsOnPage: false }) ||
            binding.GroupName is not null ||
            !supportsDetails || width < 1) {
            string scope = bands.HeaderRecordDataset is not null ? "first record" : "last record";
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal page bands",
                $"A Crystal page band that depends on the {scope} requires an ungrouped detail dataset, positioned page bands, and authored detail heights that fit on an empty RDL page.");
        }

        bool SupportsPageRecordDetail(ReportPositionedBandItem band) =>
            band.DetailDataset == binding.Dataset.Name &&
            band.Rectangle.Height >= 1 && band.Rectangle.Height <= bodyCapacity;
    }

    private XElement WritePositionedPageBand(string name, IReadOnlyList<ReportItem> bands, double width, double height,
        PositionedBinding binding, PositionedScope scope) =>
        new(_ns + name, Size("Height", height, name, positive: true), new XElement(_ns + "PrintOnFirstPage", true),
            new XElement(_ns + "PrintOnLastPage", true), WriteOptionalReportItems(WriteBandStack(bands, width, binding, scope)));

    private static bool HasPositionedDataRows(ReportItem item) => item is not (ReportPositionedDetails { Bands.Count: 0 }
        or ReportPositionedGroupItem { Headers.Count: 0, Details.Count: 0, Footers.Count: 0 });

    private (XElement? Element, double Height) WritePositionedTablix(IReadOnlyList<ReportItem> body,
        IReadOnlyList<ReportItem> pageHeaders, double width, double top, PositionedBinding binding, bool firstPageRecord) {
        const string location = "Crystal bands";
        string? name = _packageChildren is null ? null : AnonymousName("CrystalBands");
        if (name is not null) binding = binding with { DetailRegion = name };
        var rows = new List<XElement>();
        var members = new List<XElement>();
        var pageSources = WritePageRecordSources(binding).ToArray();
        bool hasDataRows = HasPositionedDataRows(body[0]);
        bool allDetailsCanHide = true;
        double height = 0;
        foreach (var header in pageHeaders) {
            AddRow(header, PositionedScope.Report, StaticMember("After", repeat: true), members);
        }

        var details = new XElement(_ns + "TablixMember", new XElement(_ns + "Group", new XAttribute("Name", AnonymousName("Details"))));
        bool hasDetails = body[0] switch {
            ReportPositionedGroupItem groupItem => groupItem.Details.Count != 0,
            ReportPositionedDetails multiple => multiple.Bands.Count != 0,
            _ => true
        };
        if (hasDetails && WritePositionedSorts(binding) is { } sorts) {
            details.Add(sorts);
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_SORT_ORDER", OfficeDiagnosticSeverity.Information,
                "The RDL renderer controls text collation, null placement and the order of records whose sort keys compare equal.",
                binding.Dataset.Name, lossKind: OfficeConversionLossKind.Approximation));
        }
        if (body[0] is ReportPositionedGroupItem grouped && binding.GroupName is { } groupName &&
            grouped.Dataset == binding.Dataset.Name && binding.Dataset.Execution?.Group is { } group) {
            var children = new List<XElement>();
            foreach (var header in grouped.Headers) {
                AddRow(header, PositionedScope.Group, GroupFurnitureMember("After", grouped.RepeatHeadersOnNewPage), children);
            }
            AddDetails(grouped.Details, children);
            foreach (var footer in grouped.Footers) AddRow(footer, PositionedScope.Group, GroupFurnitureMember("Before"), children);
            if (children.Count != 0) members.Add(WritePositionedGroup(grouped, group, groupName, children, binding));
        } else if (body[0] is ReportPositionedBandItem detail && binding.GroupName is null &&
                   detail.DetailDataset == binding.Dataset.Name) {
            AddRow(detail, PositionedScope.Detail, details, members);
        } else if (body[0] is ReportPositionedDetails multiple && binding.GroupName is null && multiple.Dataset == binding.Dataset.Name) {
            AddDetails(multiple.Bands, members);
        } else {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", location, "The Crystal detail band and dataset scope cannot be resolved.");
        }

        for (int index = 1; index < body.Count; index++) {
            AddRow(body[index], PositionedScope.Report, hasDataRows ? StaticMember("Before") : new XElement(_ns + "TablixMember"), members);
        }

        if (pageSources.Length != 0 && allDetailsCanHide) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_RECORD_SUPPRESSION", OfficeDiagnosticSeverity.Warning,
                "A fully hidden record supplies no RDL page fields. Crystal can use the first selected row for the first page header even when its detail is hidden. " +
                "Crystal can also use a suppressed single detail for the last-record footer when the band keeps its record.",
                location, lossKind: OfficeConversionLossKind.Omission));
        }

        if (rows.Count == 0) return (null, 0);

        name ??= AnonymousName("CrystalBands");
        var columns = new XElement(_ns + "TablixColumns", new XElement(_ns + "TablixColumn", Size("Width", width, name, positive: true)));
        var model = new XElement(_ns + "TablixBody", columns, new XElement(_ns + "TablixRows", rows));
        return (new XElement(_ns + "Tablix", new XAttribute("Name", name), model,
            Hierarchy("TablixColumnHierarchy", new[] { new XElement(_ns + "TablixMember") }),
            Hierarchy("TablixRowHierarchy", members), new XElement(_ns + "DataSetName", binding.Dataset.Name),
            Size("Top", top, name), Size("Width", width, name, positive: true), Size("Height", height, name, positive: true)), height);

        XElement GroupFurnitureMember(string keepWithGroup, bool repeat = false) =>
            hasDetails ? StaticMember(keepWithGroup, repeat) : new XElement(_ns + "TablixMember");

        void AddDetails(IReadOnlyList<ReportPositionedBandItem> bands, List<XElement> hierarchy) {
            if (bands.Count == 0) return;
            if (bands.Count == 1) {
                AddRow(bands[0], PositionedScope.Detail, details, hierarchy);
                return;
            }
            // A row-group header spans all visible sections of a record and
            // supplies its value on continuation pages. Give each field its
            // own zero-width header cell so the renderer can carry it forward.
            XElement detailMember = details;
            foreach (var (name, value) in pageSources) {
                if (detailMember.Element(_ns + "TablixHeader") is not null) {
                    var child = new XElement(_ns + "TablixMember");
                    detailMember.Add(new XElement(_ns + "TablixMembers", child));
                    detailMember = child;
                }
                detailMember.Add(new XElement(_ns + "TablixHeader", Size("Size", 0, name),
                    new XElement(_ns + "CellContents", WritePageRecordSource(name, value))));
            }
            var sections = new List<XElement>(bands.Count);
            foreach (var section in bands) {
                AddRow(section, PositionedScope.Detail, new XElement(_ns + "TablixMember"), sections, includePageRecordSources: false);
            }
            detailMember.Add(new XElement(_ns + "TablixMembers", sections));
            hierarchy.Add(details);
        }

        void AddRow(ReportItem item, PositionedScope scope, XElement member, List<XElement> hierarchy, bool includePageRecordSources = true) {
            _token.ThrowIfCancellationRequested();
            var band = RequireBand(item, scope);
            double bandHeight = BandHeight(band);
            string bandName = AnonymousName("Band");
            var blankObjects = scope == PositionedScope.Detail && NeedsBlankDetailCondition(band)
                ? new List<string>(band.Items.Count) : null;
            var items = WriteBandItems(band, 0, width, binding, scope, blankObjects: blankObjects);
            if (scope == PositionedScope.Detail) {
                string? blank = blankObjects is null ? null : WriteBlankDetailCondition(blankObjects, bandName);
                allDetailsCanHide &= MaySuppressSection(band) || (firstPageRecord && blank is not null);
                if (band.HasSectionSuppression || blank is not null) {
                    member.Add(WriteSectionVisibility(band, binding, scope, bandName, blank));
                }
            }
            if (scope == PositionedScope.Detail && includePageRecordSources) {
                foreach (var (name, value) in pageSources) items.Add(WritePageRecordSource(name, value));
            }
            rows.Add(WritePositionedRow(band, bandName, bandHeight, items, binding, scope));
            hierarchy.Add(member);
            height += bandHeight;
        }
    }

    private XElement? WritePositionedSorts(PositionedBinding binding) =>
        binding.Dataset.Execution is { Sorts.Count: > 0 } execution
            ? new XElement(_ns + "SortExpressions", execution.Sorts.Select(key => {
                string field = FieldValue(binding, key.Field);
                string value = key.IsCalendarDate ? $"If(IsNothing({field}), Nothing, CObj(CDate({field}).Date))" : field;
                return new XElement(_ns + "SortExpression", new XElement(_ns + "Value", "=" + value),
                    new XElement(_ns + "Direction", key.Descending ? "Descending" : "Ascending"));
            }))
            : null;

    private XElement WritePositionedRow(ReportPositionedBandItem band, string name, double height,
        IReadOnlyList<XElement> items, PositionedBinding binding, PositionedScope scope) {
        var cell = new XElement(_ns + "Rectangle", new XAttribute("Name", name), new XElement(_ns + "KeepTogether", true),
            WriteOptionalReportItems(items), WriteBandBackground(band, binding, scope));
        return new XElement(_ns + "TablixRow", Size("Height", height, name, positive: true),
            new XElement(_ns + "TablixCells", new XElement(_ns + "TablixCell", new XElement(_ns + "CellContents", cell))));
    }

    private XElement StaticMember(string keepWithGroup, bool repeat = false) =>
        new(_ns + "TablixMember", new XElement(_ns + "KeepWithGroup", keepWithGroup),
            repeat ? new XElement(_ns + "RepeatOnNewPage", true) : null);

    private XElement Hierarchy(string name, IEnumerable<XElement> members) =>
        new(_ns + name, new XElement(_ns + "TablixMembers", members));

    private XElement? WriteOptionalReportItems(IReadOnlyList<XElement> items) =>
        items.Count == 0 ? null : new XElement(_ns + "ReportItems", items);

    private IReadOnlyList<XElement> WriteBandStack(IEnumerable<ReportItem> bands, double width,
        PositionedBinding binding, PositionedScope scope, IReadOnlyList<XElement>? leadingBoxes = null) {
        var items = new List<XElement>();
        var backgrounds = leadingBoxes is null ? null : new List<XElement>();
        double top = 0;
        foreach (var entry in bands) {
            _token.ThrowIfCancellationRequested();
            string? blankField = FindPageBlankField(entry, binding, scope);
            var band = RequireBand(entry, scope, mapsBlankPageSection: blankField is not null);
            double height = BandHeight(band);
            if (IsPositionedPageScope(scope) && (band.HasSectionSuppression || blankField is not null)) {
                string name = AnonymousName("PageSection");
                var visibility = band.HasSectionSuppression ? WriteSectionVisibility(band, binding, scope, name) : null;
                var background = WriteBandBackground(band, binding, scope);
                IReadOnlyList<XElement> children = WriteBandItems(band, 0, width, binding, scope);
                if (blankField is not null) {
                    var whenBlank = new XElement(_ns + "Visibility", new XElement(_ns + "Hidden",
                        $"=System.String.IsNullOrEmpty(CStr({PositionedPageField(binding, blankField, scope)}))"));
                    if (visibility is null) {
                        visibility = whenBlank;
                    } else {
                        // Keep each physical visibility expression bound to a single ReportItems value.
                        children = [PageSection(AnonymousName("BlankPageSection"), whenBlank, children, background, 0, 0)];
                        background = null;
                    }
                }
                items.Add(PageSection(name, visibility!, children, background, top, items.Count));
                if (blankField is not null || MaySuppressSection(band)) {
                    _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_CRYSTAL_PAGE_SECTION_HEIGHT", OfficeDiagnosticSeverity.Warning,
                        "A hidden Crystal page section collapses. The RDL page section reserves the authored height, so body placement and pagination can change.",
                        name, lossKind: OfficeConversionLossKind.Omission));
                }
            } else {
                if (WriteBandBackground(band, binding, scope) is { } style) {
                    string name = AnonymousName("BandBackground");
                    (backgrounds ?? items).Add(new XElement(_ns + "Rectangle", new XAttribute("Name", name), style,
                        new XElement(_ns + "DataElementOutput", "NoOutput"),
                        new XElement(_ns + "ZIndex", items.Count), WriteRectangle(new ReportRectangle(0, top, width, height), name)));
                }
                items.AddRange(WriteBandItems(band, top, width, binding, scope, items.Count, reportHeader: scope == PositionedScope.Report));
            }
            if (!band.UnderlaysFollowing) top += height;

            XElement PageSection(string name, XElement visibility, IReadOnlyList<XElement> children, XElement? background,
                double sectionTop, int zIndex) => new(_ns + "Rectangle", new XAttribute("Name", name), visibility,
                    WriteOptionalReportItems(children), background, new XElement(_ns + "ZIndex", zIndex),
                    WriteRectangle(new ReportRectangle(0, sectionTop, width, height), name));
        }
        if (backgrounds is not null) {
            backgrounds.AddRange(leadingBoxes!);
            backgrounds.AddRange(items);
            for (int i = 0; i < backgrounds.Count; i++) backgrounds[i].SetElementValue(_ns + "ZIndex", i);
            return backgrounds;
        }
        return items;
    }

    private static string? FindPageBlankField(ReportItem entry, PositionedBinding binding, PositionedScope scope) {
        if (scope is not (PositionedScope.PageFirstRecord or PositionedScope.PageLastRecord) ||
            entry is not ReportPositionedBandItem { SuppressesIfBlank: true, Items.Count: 1 } band ||
            band.Items[0] is not ReportTextItem { Runs.Count: 1, HasTextConditions: false, DisplayText: null,
                HasOpaqueConditionalAppearance: false, NumericHighlights: null, SuppressZeroDisplay: false,
                Appearance: { Frame: false, BackgroundRgb: null } } text || text.Decoration != default || text.FormatForRun(0).Pattern is not null) {
            return null;
        }
        string? field = text.Runs[0].Definition switch {
            ReportExpressionDefinition.Field direct => direct.Name,
            ReportExpressionDefinition.FormulaField alias => alias.Name,
            _ => null
        };
        return field is not null && binding.Dataset.FieldTypes?.TryGetValue(field, out Type? type) == true && type == typeof(string)
            ? field : null;
    }

    private XElement? WriteBandBackground(ReportPositionedBandItem band, PositionedBinding binding, PositionedScope scope) {
        string? value = band.Background?.Definition is ReportExpressionDefinition.ConditionalColor color && scope == PositionedScope.Detail
            ? "=" + WritePositionedScalarFormula(color, binding, scope, "Section background",
                colorFallbackExpression: band.BackgroundRgb is int rgb && rgb >= 0 ? VbString(Color(rgb)) : "Nothing")
            : GetBandBackground(band, scope);
        return value is null ? null : new XElement(_ns + "Style", new XElement(_ns + "BackgroundColor", value));
    }

    private static string? GetBandBackground(ReportPositionedBandItem band, PositionedScope scope) {
        return band.Background switch {
            null => band.BackgroundRgb is int rgb ? Color(rgb) : null,
            { Definition: ReportExpressionDefinition.ColorLiteral literal } =>
                (literal.Rgb ?? band.BackgroundRgb) is int fill && fill >= 0 ? Color(fill) : null,
            { Definition: ReportExpressionDefinition.RecordNumberColor condition } when scope == PositionedScope.Detail =>
                FormattableString.Invariant($"=If(RowNumber(Nothing) Mod {condition.Divisor} {(condition.Negate ? "<>" : "=")} {condition.Remainder}, {SectionColor(condition.TrueRgb)}, {SectionColor(condition.FalseRgb)})"),
            _ => throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal bands",
                "The Crystal section background has no qualified RDL translation.")
        };
        string SectionColor(int? rgb) =>
            (rgb ?? band.BackgroundRgb) is int fill && fill >= 0 ? VbString(Color(fill)) : "Nothing";
    }

    private static ReportPositionedBandItem RequireBand(ReportItem item, PositionedScope scope, bool mapsBlankPageSection = false,
        bool mapsReportFooter = false) {
        if (item is ReportPositionedBandItem pageBand &&
            ((pageBand.PageBreakBefore != ReportPageBreak.None &&
                (!mapsReportFooter || pageBand.PageBreakBefore != ReportPageBreak.BeforeBand)) || pageBand.RestartPageNumberAfter)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal bands",
                "A Crystal section-level page break or deferred page number restart has no qualified RDL translation.");
        }
        if (item is not ReportPositionedBandItem band ||
            (scope is not (PositionedScope.Detail or PositionedScope.ReportLastRecord) && !IsPositionedPageScope(scope)
                && !mapsReportFooter && band.HasSectionSuppression) ||
            band.UsesLastRecord != (scope == PositionedScope.ReportLastRecord) ||
            (scope != PositionedScope.Detail && band.SuppressesIfBlank && !mapsBlankPageSection && !band.Items.Any(child => child is ReportFilledBox) &&
                !band.Items.OfType<ReportTextItem>().Any(text =>
                !text.HasTextConditions && text.Runs.All(run => !run.DependsOnPage) &&
                text.Runs.Any(run => run.Definition is ReportExpressionDefinition.Literal { Text.Length: > 0 }))) ||
            (scope != PositionedScope.Detail && band.DetailDataset is not null)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal bands",
                "A Crystal band's repetition or suppression behavior has no qualified RDL translation.");
        }
        return band;
    }

    private static double BandHeight(ReportItem item) {
        if (!(item.Rectangle.Height > 0)) {
            throw new ReportException("RDL_EXPORT_CRYSTAL_LAYOUT", "Crystal bands", "A Crystal band requires a positive height.");
        }
        return item.Rectangle.Height;
    }

    private static (double Height, double UnderlayBottom) MeasureReportHeader(IReadOnlyList<ReportItem> bands) {
        double height = 0;
        double underlayBottom = 0;
        foreach (var item in bands) {
            double bandHeight = BandHeight(item);
            if (item is ReportPositionedBandItem { UnderlaysFollowing: true } underlay) {
                double paintedHeight = GetBandBackground(underlay, PositionedScope.Report) is not null ? bandHeight : 0;
                foreach (var child in underlay.Items) {
                    double stroke = child switch {
                        ReportHorizontalRule rule => rule.Thickness,
                        ReportFilledBox box => box.Stroke?.Thickness ?? 0,
                        _ => 0
                    };
                    paintedHeight = Math.Max(paintedHeight, child.Rectangle.Top + child.Rectangle.Height + stroke / 2);
                }
                if (paintedHeight > 0) underlayBottom = Math.Max(underlayBottom, height + paintedHeight);
            } else {
                height += bandHeight;
            }
        }
        return (height, underlayBottom);
    }
}
