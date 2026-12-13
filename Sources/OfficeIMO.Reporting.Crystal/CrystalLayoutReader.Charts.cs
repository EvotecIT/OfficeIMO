using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    // The title and font fields are decoded independently. Until the remaining chart style fields
    // are understood, qualify only the observed column style for the approximate preview.
    private const string CrossTabColumnChartStyle = "1fe8fde5e888c9561c56578e7387fa927dd01a97d353ef8fc405856c85ae83df";

    private const string FirstExtendedChartStyle = "1905589665cc522add62969dd0bc24ede3cbb36e0a382ce1ea1cc9c5951eb154";
    private const string SecondExtendedChartStyle = "810d6fdece03ba016be002833e739f8bfb263a4048b347920db06119384135ef";
    private const string PieChartStyle = "561eb8d430408a99fc1006b2b8041e13b71532902d99fcd4d9e4279af0ffa028";
    private const string DoughnutChartStyle = "50a320c696e6ed2145fa004b217a14b5741028131a07a83e86bd754f4d34c1a8";

    private ReportChartItem ReadChart(CrystalRecordReader records, CrystalRecordReader opening) {
        int offset = opening.Position;
        var chart = CrystalChartRecords.ReadObject(opening);
        var geometry = chart.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        Require(geometry.ReadInt32() == 0 && geometry.ReadInt32() == 0 && ReadString(geometry).Length == 0
            && geometry.ReadSignedInt32() == -1 && geometry.ReadSignedInt32() == -1 && geometry.Remaining == 0,
            "Extended chart geometry");
        Require(width > 0 && height > 0 && chart.ReadInt32() == 0 && chart.Remaining == 0
            && opening.ReadUInt16() == 1440 && opening.ReadUInt16() == 1440, "Chart geometry");
        var (left, top) = ReadObjectPosition(records);
        var format = records.ReadRecord(0x00fd, Schema);
        var border = ReadTextBorder(records, chartObject: true);
        Require(records.ReadRecord(0x0009, Schema).Remaining == 32, "Chart default font record");
        var group = _isVersionFourteen && !_subreport ? _dataset.Execution?.Group : null;
        var (key, groupSummary, groupOptions, presentation, detailGrid) = CrystalChartRecords.ReadSource(records, allowGroupOptionOne: group is not null,
            allowDetailGrid: _isVersionFourteen, versionTwelve: _isVersionTwelve);
        int groupedShape = group is { IsCalendarMonth: false } && groupSummary is not null ? presentation.PeekByte(0) : 0;
        bool isExtendedShape = groupedShape is 3 or 4 or 12 or 14;
        Require(ReadObjectFormatProperties(format, out bool grows, out _, supportsVisibility: false,
            expectedTail: group?.IsCalendarMonth == true || isExtendedShape || detailGrid is not null
                ? FitToBoxObjectFormatTail : CrossTabObjectFormatTail) == 0
            && !grows, "Chart object formatting");
        var bounds = new ReportRectangle(left, top, width, height);
        if (detailGrid is not null) {
            Require(border == default && _chartGrids.ContainsKey(offset), "Detail value grid chart binding or frame");
            return ReadNumericChart(bounds, _chartGrids[offset], presentation);
        }
        if (group is { IsCalendarMonth: true }) {
            Require(groupSummary is not null && border == default, "Calendar chart source or frame");
            return ReadCalendarChart(bounds, group, groupSummary!, groupOptions, presentation);
        }
        if (isExtendedShape) {
            var (shape, expectedOption) = groupedShape switch {
                3 => ("Pie", 1),
                4 => ("Doughnut", 2),
                12 => ("Gauge", 2),
                _ => ("Funnel", 1)
            };
            Require(border == default && groupOptions == expectedOption
                && _dataset.FieldTypes?.TryGetValue(group!.Field, out Type? groupType) == true && groupType == typeof(string),
                $"{shape} chart source or frame");
            return groupedShape switch {
                3 or 4 => ReadPieChart(bounds, group!, groupSummary!, presentation, groupedShape),
                12 => ReadGaugeChart(bounds, group!, groupSummary!, presentation),
                _ => ReadFunnelChart(bounds, group!, groupSummary!, presentation)
            };
        }
        if (groupSummary is not null) {
            Require(groupOptions == 2, "Grouped chart source option");
            return ReadGroupedChart(bounds, border, groupSummary, presentation);
        }
        Require(border == default, "Cross-tab chart object formatting");
        var binding = _crossTabs.SingleOrDefault(item => item.ObjectKey == key);
        if (binding is null) throw Unsupported("Rendering Crystal chart objects outside the cross-tab source profile");

        var (title, categoryTitle, valueTitle) = ReadChartTitles(presentation, expectedProfile: 0);
        string font = ReadString(presentation);
        for (int i = 1; i < 8; i++) Require(ReadString(presentation) == font, "Mixed cross-tab chart fonts");
        Require(font == "Arial" && presentation.Remaining == 264
            && CrystalReportImport.GetSha256(presentation.ReadBytes(264)) == CrossTabColumnChartStyle,
            "Cross-tab column chart presentation");
        Require(binding.Definition.IsSimpleSum, "Grouped cross-tab chart");
        return new ReportCrossTabChartItem(bounds, binding.Definition, title, categoryTitle, valueTitle, font);
    }

    private ReportNumericChartItem ReadNumericChart(ReportRectangle rectangle, ReportChartGrid grid, CrystalRecordReader presentation) {
        var (type, optionsHash) = (presentation.ReadUInt16(), grid.Summaries.Count) switch {
            (0x0746, 2) => (OfficeChartType.Scatter, FirstExtendedChartStyle),
            (0x095a, 3) => (OfficeChartType.Bubble, SecondExtendedChartStyle),
            _ => throw Unsupported("Detail value grid chart type, subtype or measures")
        };
        var (title, categoryTitle, valueTitle) = ReadExtendedChartPresentation(presentation, optionsHash, type.ToString());
        return new ReportNumericChartItem(rectangle, grid, type, title, categoryTitle, valueTitle, "Arial");
    }

    private ReportGroupedChartItem ReadCalendarChart(ReportRectangle rectangle, ReportRecordGroup group,
        CrystalRecordReader source, int groupOptions, CrystalRecordReader presentation) {
        int profile = (presentation.PeekByte(0) << 8) | presentation.PeekByte(1);
        var (type, operation, label, valueType, expectedOptions, optionsHash) = profile switch {
            0x010a => (OfficeChartType.Line, ReportSummaryOperation.Count, "Count of ", typeof(int), 1, FirstExtendedChartStyle),
            0x0214 => (OfficeChartType.Area, ReportSummaryOperation.Sum, "Sum of ", typeof(double), 2, SecondExtendedChartStyle),
            _ => throw Unsupported("Calendar chart type or subtype")
        };
        Require(groupOptions == expectedOptions, "Calendar chart source option");
        var (name, summary) = ReadSingleChartSummary(source, operation, label, valueType, "Calendar");
        Require(presentation.ReadUInt16() == profile, "Calendar chart type or subtype");
        var (title, categoryTitle, valueTitle) = ReadExtendedChartPresentation(presentation, optionsHash, "Calendar");
        return new ReportGroupedChartItem(rectangle, DatasetName, group, summary, title, categoryTitle, valueTitle,
            "Arial", borderRgb: null, chartType: type, seriesName: name, showLegend: true, showBackground: false);
    }

    private ReportGroupedChartItem ReadFunnelChart(ReportRectangle rectangle, ReportRecordGroup group,
        CrystalRecordReader source, CrystalRecordReader presentation) {
        var (name, summary) = ReadSingleChartSummary(source, ReportSummaryOperation.Count, "Count of ", typeof(int), "Funnel");
        Require(presentation.ReadNarrow() == 14 && presentation.ReadNarrow() == 140, "Funnel chart type or subtype");
        var (title, categoryTitle, valueTitle) = ReadExtendedChartPresentation(presentation, FirstExtendedChartStyle, "Funnel");
        Require(categoryTitle.Length == 0 && valueTitle.Length == 0, "Funnel chart axes");
        return new ReportGroupedChartItem(rectangle, DatasetName, group, summary, title, categoryTitle, valueTitle,
            "Arial", borderRgb: null, chartType: OfficeChartType.Funnel, seriesName: name, showLegend: true, showBackground: false);
    }

    private ReportGroupedChartItem ReadPieChart(ReportRectangle rectangle, ReportRecordGroup group,
        CrystalRecordReader source, CrystalRecordReader presentation, int type) {
        var (chartType, subtype, optionsHash) = type == 3
            ? (OfficeChartType.Pie, 30, PieChartStyle) : (OfficeChartType.Doughnut, 40, DoughnutChartStyle);
        string shape = chartType.ToString();
        var (name, summary) = ReadSingleChartSummary(source, ReportSummaryOperation.Count, "Count of ", typeof(int), shape);
        Require(presentation.ReadNarrow() == type && presentation.ReadNarrow() == subtype, $"{shape} chart type or subtype");
        var (title, categoryTitle, valueTitle) = ReadExtendedChartPresentation(presentation, optionsHash, shape, optionsLength: 280);
        Require(categoryTitle.Length == 0 && valueTitle.Length == 0, $"{shape} chart axes");
        return new ReportGroupedChartItem(rectangle, DatasetName, group, summary, title, categoryTitle, valueTitle,
            "Arial", borderRgb: null, chartType: chartType, seriesName: name, showLegend: true, showBackground: false);
    }

    private (string Name, ReportRecordSummary Summary) ReadSingleChartSummary(CrystalRecordReader source,
        ReportSummaryOperation operation, string prefix, Type valueType, string chartType) {
        Require(source.ReadInt32() == 0 && source.ReadUInt16() == 1, $"{chartType} chart series count");
        var binding = ReadChartSummary(source, operation, prefix, valueType, chartType);
        Require(source.Matches([0, 0, 0, 1]), $"{chartType} chart summary");
        return binding;
    }

    private (string Name, ReportRecordSummary Summary) ReadChartSummary(CrystalRecordReader source,
        ReportSummaryOperation operation, string prefix, Type valueType, string chartType, bool allowCalculated = false) {
        var (name, pool, index) = ReadFieldReference(source);
        Require(pool == 2 && _sums.TryGetValue(index, out var summary) &&
            summary is { InGroup: true, AsPercentageOfReport: false } && summary.Operation == operation
            && name == prefix + summary.Field && (summary.Calculation is null
                ? _dataset.FieldTypes?.TryGetValue(summary.Field, out Type? actualType) == true && actualType == valueType
                : allowCalculated), $"{chartType} chart summary");
        return (name, _sums[index]);
    }

    private ReportGroupedGaugeItem ReadGaugeChart(ReportRectangle rectangle, ReportRecordGroup group,
        CrystalRecordReader source, CrystalRecordReader presentation) {
        Require(source.ReadInt32() == 0 && source.ReadUInt16() == 2, "Gauge chart series count");
        var (_, count) = ReadChartSummary(source, ReportSummaryOperation.Count, "Count of ", typeof(int), "Gauge");
        var (_, target) = ReadChartSummary(source, ReportSummaryOperation.Average, "Avg of ", typeof(double), "Gauge",
            allowCalculated: true);
        Require(source.Matches([0, 0, 0, 1]), "Gauge chart summary");
        Require(presentation.ReadNarrow() == 12 && presentation.ReadNarrow() == 120, "Gauge chart type or subtype");
        var (title, categoryTitle, valueTitle) = ReadExtendedChartPresentation(presentation, SecondExtendedChartStyle, "Gauge");
        Require(categoryTitle.Length == 0 && valueTitle.Length == 0, "Gauge chart axes");
        return new ReportGroupedGaugeItem(rectangle, DatasetName, group, count, target, title, "Arial");
    }

    private (string Title, string CategoryTitle, string ValueTitle) ReadExtendedChartPresentation(
        CrystalRecordReader presentation, string optionsHash, string chartType, int optionsLength = 278) {
        var titles = ReadChartTitles(presentation);
        for (int i = 0; i < 8; i++) Require(ReadString(presentation) == "MS Shell Dlg", $"{chartType} chart font");
        // Admit the complete observed style until its remaining flags can be projected individually.
        Require(presentation.Remaining == optionsLength
            && CrystalReportImport.GetSha256(presentation.ReadBytes(optionsLength)) == optionsHash,
            $"{chartType} chart presentation");
        return titles;
    }

    private ReportGroupedChartItem ReadGroupedChart(ReportRectangle rectangle, TextBorder border,
        CrystalRecordReader source, CrystalRecordReader presentation) {
        Require(!_subreport && border is { Frame: true, Shadow: false, Fill: null }, "Grouped chart object formatting");
        Require(source.ReadInt32() == 0 && source.ReadUInt16() == 1, "Grouped chart source");
        var (name, pool, index) = ReadFieldReference(source);
        var group = _dataset.Execution?.Group;
        Require(source.Matches([0, 0, 0, 1]) && group is { IsCalendarMonth: false } && pool == 2, "Grouped chart source");
        if (!_sums.TryGetValue(index, out var summary) || summary is not {
                Operation: ReportSummaryOperation.Sum, InGroup: true, AsPercentageOfReport: false, Calculation: null
            }
            || name != "Sum of " + summary.Field || _dataset.FieldTypes?.TryGetValue(summary.Field, out Type? valueType) != true
            || valueType != typeof(decimal)) {
            throw Unsupported("The grouped chart requires an absolute grouped Currency sum.");
        }

        var (title, categoryTitle, valueTitle) = ReadChartTitles(presentation, expectedProfile: 1);
        for (int i = 0; i < 8; i++) {
            Require(ReadString(presentation) == (i == 2 ? "Garamond" : "Arial"), "Grouped column chart fonts");
        }
        // The observed versions share the same presentation except for one unqualified byte.
        // Accept the complete observed profiles while the renderer reports differences in appearance.
        Require(presentation.Remaining == 264 && CrystalReportImport.GetSha256(presentation.ReadBytes(264)) is
            "f0b90d1a99f28500c6969d6fe09cecd1c1fedf887490af0e9ead811731b7a24b" or
            "f0d474ac99cc1e01ed81a74c911cbc1ed4c297089cc117421fbb8566a30ab76e" or
            "15df97e1ed0876d6e68d505c37be9f9f801cf5ad19bd68ccd8c1b17a7cea58ab" or
            "4c49df2e0dc715c83d2050a5a303335c46c843625924f0346bc2740b9453d86c",
            "Grouped column chart presentation");
        return new ReportGroupedChartItem(rectangle, DatasetName, group!, summary, title, categoryTitle, valueTitle,
            "Arial", border.Rgb ?? 0);
    }

    private (string Title, string CategoryTitle, string ValueTitle) ReadChartTitles(CrystalRecordReader presentation, int expectedProfile) {
        Require(presentation.ReadUInt16() == expectedProfile, "Chart presentation");
        return ReadChartTitles(presentation);
    }

    private (string Title, string CategoryTitle, string ValueTitle) ReadChartTitles(CrystalRecordReader presentation) {
        string title = ReadString(presentation);
        for (int i = 0; i < 4; i++) Require(ReadString(presentation).Length == 0, "Additional chart titles");
        string categoryTitle = ReadString(presentation);
        string valueTitle = ReadString(presentation);
        Require(ReadString(presentation).Length == 0, "Additional chart titles");
        return (title, categoryTitle, valueTitle);
    }
}
