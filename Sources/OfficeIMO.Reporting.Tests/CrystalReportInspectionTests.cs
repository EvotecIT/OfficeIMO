using OfficeIMO.Reporting.Crystal;

namespace OfficeIMO.Reporting.Tests;

public sealed class CrystalReportInspectionTests {
    [Fact]
    public void CrossTabInventoryCountsTheObjectAndKeepsItsAxesOutOfReportGroups() {
        byte[] definition = [
            .. Record(0x008d), .. Record(0x00b9, Record(0x00b8)), .. Record(0x00e5),
            .. Record(0x00e5), .. Record(0x007f), .. Record(0x00a5), .. Record(0x00ba),
            .. Record(0x00a5), .. Record(0x008e), .. Record(0x00e5)
        ];

        var features = CrystalReportInspection.ReadFeatures(definition, default);

        Assert.Equal(1, features[CrystalReportFeature.Group]);
        Assert.Equal(1, features[CrystalReportFeature.TextObject]);
        Assert.False(features.ContainsKey(CrystalReportFeature.Summary));
        Assert.Equal(1, features[CrystalReportFeature.CrossTabObject]);
    }

    [Fact]
    public void CrossTabInventoryRejectsAMissingObjectEndBeforeTheReportHeaderEnds() {
        byte[] definition = [
            .. Record(0x008d), .. Record(0x00b9, Record(0x00b8)), .. Record(0x00e5), .. Record(0x008e),
            .. Record(0x00e5)
        ];

        var error = Assert.Throws<InvalidDataException>(() => CrystalReportInspection.ReadFeatures(definition, default));
        Assert.Contains("cross-tab", error.Message);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(9)]
    public void ChartInventoryKeepsChartLocalGroupsAndSummariesOutOfTheReport(byte chartSource) {
        byte[] definition = [
            .. Record(0x008d), .. ChartWithoutEnd(chartSource), .. Record(0x00b5),
            .. Record(0x00a5), .. Record(0x008e), .. Record(0x00e5), .. Record(0x007f)
        ];

        var features = CrystalReportInspection.ReadFeatures(definition, default);

        Assert.Equal(1, features[CrystalReportFeature.ChartObject]);
        Assert.Equal(1, features[CrystalReportFeature.Group]);
        Assert.Equal(1, features[CrystalReportFeature.Summary]);
        Assert.Equal(1, features[CrystalReportFeature.TextObject]);
    }

    [Fact]
    public void ChartInventoryRejectsAMissingObjectEndBeforeTheReportHeaderEnds() {
        byte[] definition = [
            .. Record(0x008d), .. ChartWithoutEnd(0), .. Record(0x008e), .. Record(0x00e5)
        ];

        var error = Assert.Throws<InvalidDataException>(() => CrystalReportInspection.ReadFeatures(definition, default));
        Assert.Contains("chart is missing its end record", error.Message);
    }

    private static byte[] ChartWithoutEnd(byte chartSource) => [
        .. Record(0x00b4, [.. Record(0x00b3, Record(0x00ae)), 0, 0, 0, 0]),
        .. Record(0x00be), .. Record(0x00fd), .. Record(0x00ed), .. Record(0x0009),
        .. Record(0x0128), .. Record(0x011c, 0, 0, chartSource, 0, 1), .. Record(0x0126, 0),
        .. Record(0x007f, 1), .. Record(0x00e5, 1), .. Record(0x00e6), .. Record(0x013f, 0, 0), .. Record(0x0140),
        .. Record(0x013f, 0, 1), .. Record(0x0140), .. Record(0x0127), .. Record(0x011d),
        .. Record(0x0121), .. Record(0x0129)
    ];

    private static byte[] Record(ushort tag, params byte[] payload) =>
        [(byte)(0x60 | tag >> 8), (byte)tag, 0x07, 0x00, checked((byte)payload.Length), .. payload];
}
