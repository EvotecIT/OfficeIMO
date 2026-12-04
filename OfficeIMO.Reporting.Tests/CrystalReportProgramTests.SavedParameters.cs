using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void SavedReportUsesCapturedValuesAndOnlyTheCommandBindingRequiresFreshRowsToChange() {
        var parameters = ReadSavedParameters(SavedParameters(SavedNumber(1, 11), SavedNumber(0, 4, Mirror(4))));
        var text = parameters.Select((parameter, index) => new ReportTextItem(new ReportRectangle(80 * index, 0, 72, 15),
            new[] { new CrystalStaticExpression(parameter.Name, scope => scope.Parameter<double>(parameter.Name)) }, 10)).ToArray();
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), text);
        var section = new ReportSection(612, 792, 18, 18, 18, 18, 16, new[] { band }, UseStandardFontMetrics: true);
        var definition = new ReportDefinition(ReportDefinition.CrystalPositionedProfile, Array.Empty<ReportDataset>(),
            new[] { section }, CultureInfo.InvariantCulture, parameters: parameters);
        ReportPlan plan = definition.Compile(ReportOutputs.Pdf);

        Assert.Equal(new object[] { 4d, 11d }, PrintedValues(plan.Prepare(new ReportRunOptions())));
        var options = new ReportRunOptions();
        options.Parameters.Set("Document", 4);
        options.Parameters.Set("Language", 9);
        PreparedReport prepared = plan.Prepare(options);
        options.Parameters.Set("Document", 8);
        options.Parameters.Set("Language", 3);

        var failure = Assert.Throws<ReportException>(() => plan.Prepare(options));
        Assert.Equal("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
        Assert.Equal(new object[] { 4d, 9d }, PrintedValues(prepared));
        Assert.Equal(new object[] { 4d, 9d }, PrintedValues(prepared));
    }

    [Theory]
    [InlineData(0, 4)]
    [InlineData(2, 4)]
    [InlineData(1, 8)]
    public void UnassociatedOrContradictorySavedValuesRequireFreshApplicationRows(int secondOrdinal, double mirrored) {
        var source = SavedParameters(SavedNumber(0, 4, Mirror(mirrored)), SavedNumber(secondOrdinal, 11));
        var failure = Assert.Throws<ReportException>(() => ReadSavedParameters(source));

        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
    }

    [Theory]
    [InlineData("<Value>4<Unexpected /></Value>")]
    [InlineData("<Value xsi:nil=\"true\">4</Value>")]
    public void PromptMirrorMustContainAnUnambiguousScalar(string value) {
        string ambiguous = Mirror(4).Replace("<Value>4</Value>", value);
        var source = SavedParameters(SavedNumber(0, 4, ambiguous), SavedNumber(1, 11));

        var failure = Assert.Throws<ReportException>(() => ReadSavedParameters(source));
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
    }

    [Fact]
    public void PromptMirrorsShareTheTextBudget() {
        string mirror = Mirror(4);
        var source = SavedParameters(SavedNumber(0, 4, mirror), SavedNumber(1, 4, mirror));
        var limits = new OfficeLegacyImportLimits { MaxTextCharacters = Encoding.UTF8.GetByteCount(mirror) };

        var failure = Assert.Throws<OfficeInspectionResourceLimitException>(() => ReadSavedParameters(source, limits));
        Assert.Equal(nameof(OfficeLegacyImportLimits.MaxTextCharacters), failure.LimitName);
    }

    private static object?[] PrintedValues(PreparedReport prepared) => Assert.Single(prepared.Run().Pages).Items
        .OfType<PlacedReportText>().Select(item => item.ScalarValue).ToArray();

    private static IReadOnlyList<ReportParameter> ReadSavedParameters(byte[] source, OfficeLegacyImportLimits? limits = null) =>
        CrystalSavedReportParameters.Read(source, new[] {
            new ReportParameter("Document", typeof(double)), new ReportParameter("Language", typeof(double))
        }, new[] { new CrystalParameterBinding(0, true), new CrystalParameterBinding(1, false) },
            limits ?? new OfficeLegacyImportLimits(), default);

    private static byte[] SavedParameters(params byte[][] values) => [
        .. Record(0x012f, [0, 1, 0, 0, 0, 0]),
        .. ParameterRecord(0x003b, 1, [0, 0, 0, 1, 0, 1, 0, 0]),
        .. ParameterRecord(0x0030, 1, [.. Word(1), .. Word(values.Length), .. new byte[12]]),
        .. values.SelectMany(value => value), .. ParameterRecord(0x0077, 1, new byte[4]),
        .. ParameterRecord(0x0033, 1, []), .. ParameterRecord(0x003c, 1, []), .. Record(0x0130)
    ];

    private static byte[] SavedNumber(int ordinal, double value, string? mirror = null) {
        byte[] xml = mirror is null ? [] : Encoding.UTF8.GetBytes(mirror);
        return ParameterRecord(0x0031, 2, [.. Dword(ordinal), 6, .. Word(0), .. Word(1), .. NumberChoice(value),
            .. Word(0), .. Word(0), .. Word(1), .. Word(mirror is null ? 0 : 1),
            .. (mirror is null ? Array.Empty<byte>() : [.. Dword(xml.Length), .. xml]), .. Word(0)]);
    }

    private static byte[] ParameterRecord(ushort tag, byte schema, byte[] payload) {
        byte[] record = Record(tag, payload);
        record[3] = schema;
        return record;
    }

    private static string Mirror(double value) => """
        <CRMetaObjects xmlns="http://www.crystaldecisions.com/report" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
          <MetaObject><Object xsi:type="Values"><Value xsi:type="DiscreteValue"><IsNull>false</IsNull><Value>
        """ + value.ToString(CultureInfo.InvariantCulture) + "</Value></Value></Object></MetaObject></CRMetaObjects>";
}
