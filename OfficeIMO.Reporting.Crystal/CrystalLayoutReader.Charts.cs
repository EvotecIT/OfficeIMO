using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    // The title and font fields are decoded independently. Until the remaining chart style fields
    // are understood, qualify only the observed column style for the approximate preview.
    private const string CrossTabColumnChartStyle = "1fe8fde5e888c9561c56578e7387fa927dd01a97d353ef8fc405856c85ae83df";

    private ReportCrossTabChartItem ReadCrossTabChart(CrystalRecordReader records, CrystalRecordReader opening) {
        var chart = CrystalChartRecords.ReadObject(opening);
        var geometry = chart.ReadRecord(0x009e, Schema);
        var (width, height) = ReadObjectSize(geometry);
        Require(geometry.ReadInt32() == 0 && geometry.ReadInt32() == 0 && ReadString(geometry).Length == 0
            && geometry.ReadSignedInt32() == -1 && geometry.ReadSignedInt32() == -1 && geometry.Remaining == 0,
            "Extended cross-tab chart geometry");
        Require(width > 0 && height > 0 && chart.ReadInt32() == 0 && chart.Remaining == 0
            && opening.ReadUInt16() == 1440 && opening.ReadUInt16() == 1440, "Cross-tab chart geometry");
        var (left, top) = ReadObjectPosition(records);
        Require(ReadObjectFormat(records, out bool grows, expectedTail: CrossTabObjectFormatTail) == 0 && !grows
            && ReadTextBorder(records, chartObject: true) == default, "Cross-tab chart object formatting");
        Require(records.ReadRecord(0x0009, Schema).Remaining == 32, "Cross-tab chart default font record");
        var (key, presentation) = CrystalChartRecords.ReadSource(records);
        var binding = _crossTabs.SingleOrDefault(item => item.ObjectKey == key);
        if (binding is null) throw Unsupported("Rendering Crystal chart objects outside the cross-tab source profile");

        Require(presentation.ReadUInt16() == 0, "Cross-tab chart presentation");
        string title = ReadString(presentation);
        for (int i = 0; i < 4; i++) Require(ReadString(presentation).Length == 0, "Additional cross-tab chart titles");
        string categoryTitle = ReadString(presentation);
        string valueTitle = ReadString(presentation);
        Require(ReadString(presentation).Length == 0, "Additional cross-tab chart titles");
        string font = ReadString(presentation);
        for (int i = 1; i < 8; i++) Require(ReadString(presentation) == font, "Mixed cross-tab chart fonts");
        Require(font == "Arial" && presentation.Remaining == 264
            && CrystalReportImport.GetSha256(presentation.ReadBytes(264)) == CrossTabColumnChartStyle,
            "Cross-tab column chart presentation");
        return new ReportCrossTabChartItem(new ReportRectangle(left, top, width, height), CrossTab(binding),
            title, categoryTitle, valueTitle, font);
    }

    private static ReportCrossTab CrossTab(CrystalCrossTabBinding binding) =>
        new(DatasetName, binding.RowField.Name, binding.ColumnField.Name, binding.ValueField.Name, Floating: false);
}
