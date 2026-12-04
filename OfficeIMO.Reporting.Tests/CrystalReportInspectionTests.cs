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

    private static byte[] Record(ushort tag, params byte[] payload) =>
        [(byte)(0x60 | tag >> 8), (byte)tag, 0x07, 0x00, checked((byte)payload.Length), .. payload];
}
