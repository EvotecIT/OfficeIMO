using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    // The title and font fields are decoded independently. Until the remaining chart style fields
    // are understood, qualify only the observed column style for the approximate preview.
    private const string CrossTabColumnChartStyle = "1fe8fde5e888c9561c56578e7387fa927dd01a97d353ef8fc405856c85ae83df";

    private ReportColumnChartItem ReadChart(CrystalRecordReader records, CrystalRecordReader opening) {
        var chart = CrystalChartRecords.ReadObject(opening);
        var geometry = chart.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        Require(geometry.ReadInt32() == 0 && geometry.ReadInt32() == 0 && ReadString(geometry).Length == 0
            && geometry.ReadSignedInt32() == -1 && geometry.ReadSignedInt32() == -1 && geometry.Remaining == 0,
            "Extended chart geometry");
        Require(width > 0 && height > 0 && chart.ReadInt32() == 0 && chart.Remaining == 0
            && opening.ReadUInt16() == 1440 && opening.ReadUInt16() == 1440, "Chart geometry");
        var (left, top) = ReadObjectPosition(records);
        Require(ReadObjectFormat(records, out bool grows, expectedTail: CrossTabObjectFormatTail) == 0 && !grows,
            "Chart object formatting");
        var border = ReadTextBorder(records, chartObject: true);
        Require(records.ReadRecord(0x0009, Schema).Remaining == 32, "Chart default font record");
        var (key, groupSummary, presentation) = CrystalChartRecords.ReadSource(records);
        var bounds = new ReportRectangle(left, top, width, height);
        if (groupSummary is not null) return ReadGroupedChart(bounds, border, groupSummary, presentation);
        Require(border == default, "Cross-tab chart object formatting");
        var binding = _crossTabs.SingleOrDefault(item => item.ObjectKey == key);
        if (binding is null) throw Unsupported("Rendering Crystal chart objects outside the cross-tab source profile");

        var (title, categoryTitle, valueTitle) = ReadChartTitles(presentation, expectedProfile: 0);
        string font = ReadString(presentation);
        for (int i = 1; i < 8; i++) Require(ReadString(presentation) == font, "Mixed cross-tab chart fonts");
        Require(font == "Arial" && presentation.Remaining == 264
            && CrystalReportImport.GetSha256(presentation.ReadBytes(264)) == CrossTabColumnChartStyle,
            "Cross-tab column chart presentation");
        return new ReportCrossTabChartItem(bounds, CrossTab(binding), title, categoryTitle, valueTitle, font);
    }

    private ReportGroupedChartItem ReadGroupedChart(ReportRectangle rectangle, TextBorder border,
        CrystalRecordReader source, CrystalRecordReader presentation) {
        Require(!_subreport && border is { Frame: true, Shadow: false, Fill: null }, "Grouped chart object formatting");
        Require(source.ReadInt32() == 0 && source.ReadUInt16() == 1, "Grouped chart source");
        var (name, pool, index) = ReadFieldReference(source);
        var group = _dataset.Execution?.Group;
        Require(source.Matches([0, 0, 0, 1]) && group is not null && pool == 2, "Grouped chart source");
        if (!_sums.TryGetValue(index, out var summary) || summary is not { InGroup: true, AsPercentageOfReport: false, Calculation: null }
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
        string title = ReadString(presentation);
        for (int i = 0; i < 4; i++) Require(ReadString(presentation).Length == 0, "Additional chart titles");
        string categoryTitle = ReadString(presentation);
        string valueTitle = ReadString(presentation);
        Require(ReadString(presentation).Length == 0, "Additional chart titles");
        return (title, categoryTitle, valueTitle);
    }

    private static ReportCrossTab CrossTab(CrystalCrossTabBinding binding) =>
        new(DatasetName, binding.RowField.Name, binding.ColumnField.Name, binding.ValueField.Name, Floating: false) {
            ColumnGrouping = binding.ColumnGrouping
        };
}
