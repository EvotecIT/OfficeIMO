using System.Globalization;
using System.Text;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(0, 1, true)]
    [InlineData(1, 22, true)]
    [InlineData(1, 22, false)]
    public void SavedReportUsesCapturedValuesAndOnlyTheCommandBindingRequiresFreshRowsToChange(int commandId,
        int languageId, bool hasLabelMarker) {
        var source = SavedParameters(SavedNumber(languageId, 11), SavedNumber(commandId, 4, Mirror(4), hasLabelMarker));
        var parameters = ReadSavedParameters(source, commandId: commandId, languageId: languageId);
        var text = parameters.Select((parameter, index) => new ReportTextItem(new ReportRectangle(80 * index, 0, 72, 15),
            new[] { new CrystalStaticExpression(parameter.Name, scope => scope.Parameter<double>(parameter.Name)) }, 10)).ToArray();
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), text);
        var section = new ReportSection(612, 792, 18, 18, 18, 18, 16, new[] { band }, UseStandardFontMetrics: true);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, Array.Empty<ReportDataset>(),
            new[] { section }, CultureInfo.InvariantCulture, parameters: parameters);
        ReportPlan plan = definition.Compile(ReportOutputs.Pdf);

        Assert.Equal(new object[] { 4d, 11d }, PrintedValues(plan.Prepare(new ReportData())));
        var options = new ReportData();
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
        var limits = new LegacyImportLimits { MaxTextCharacters = Encoding.UTF8.GetByteCount(mirror) };

        var failure = Assert.Throws<OfficeLimitExceededException>(() => ReadSavedParameters(source, limits));
        Assert.Equal(nameof(LegacyImportLimits.MaxTextCharacters), failure.LimitName);
    }

    [Fact]
    public void SavedStringCommandBindsByDeclaredIdentifierAndRequiresFreshRowsToChange() {
        var saved = Assert.Single(ReadSavedCommand(SavedCommand()));
        var expression = new CrystalStaticExpression(saved.Name, scope => scope.Parameter<string>(saved.Name));
        var item = new ReportTextItem(new ReportRectangle(0, 0, 72, 15), new[] { expression }, 10);
        var band = new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, 16), new[] { item });
        var section = new ReportSection(612, 792, 18, 18, 18, 18, 16, new[] { band }, UseStandardFontMetrics: true);
        var definition = new ReportDocument(ReportDocument.CrystalPositionedProfile, Array.Empty<ReportDataset>(),
            new[] { section }, CultureInfo.InvariantCulture, parameters: new[] { saved });
        ReportPlan plan = definition.Compile(ReportOutputs.Pdf);

        Assert.Equal("Account7", Assert.Single(PrintedValues(plan.Prepare(new ReportData()))));
        var options = new ReportData();
        options.Parameters.Set(saved.Name, "account7");
        Assert.Equal("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
    }

    [Theory]
    [InlineData(0, 9, 0, true, true)]
    [InlineData(6, 8, 0, true, true)]
    [InlineData(6, 9, 1, true, true)]
    [InlineData(6, 9, 0, false, true)]
    [InlineData(6, 9, 0, true, false)]
    public void SavedStringCommandRejectsUnassociatedOrUnqualifiedCaptures(int identifier, int size,
        int promptingInfo, bool commandBinding, bool stringCommandProfile) {
        var failure = Assert.Throws<ReportException>(() => ReadSavedCommand(SavedCommand(identifier, size, promptingInfo),
            commandBinding, stringCommandProfile));
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
    }

    [Fact]
    public void ContradictoryStringLengthsAreRejectedBeforeConsumingTheTextBudget() {
        var limits = new LegacyImportLimits { MaxTextCharacters = 4 };

        var failure = Assert.Throws<ReportException>(() => ReadSavedCommand(SavedCommand(size: 2), limits: limits));

        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
    }

    [Fact]
    public void LinkedSavedParametersBindMixedRootValuesAndProveEachEmptyChildScope() {
        var parameters = ReadLinkedCapture([12, 3], "24");
        Assert.Equal((72d, true), (Assert.IsType<double>(parameters[0].SavedValue?.Value), parameters[0].SavedValue!.Value.IsFixed));
        Assert.Equal(("24", true), (Assert.IsType<string>(parameters[1].SavedValue?.Value), parameters[1].SavedValue!.Value.IsFixed));
    }

    [Fact]
    public void LinkedReportsCanReadLegacyRootOnlyParameterCaptures() {
        int[] childIds = [3, 12];
        var numeric = ReadSavedParameters(SavedParameters(SavedNumber(0, 4), SavedNumber(1, 11)), emptyChildScopes: childIds);
        Assert.Equal(4d, Assert.IsType<double>(numeric[0].SavedValue?.Value));

        var command = Assert.Single(ReadSavedCommand(SavedCommand(), emptyChildScopes: childIds));
        Assert.Equal("Account7", command.SavedValue?.Value);
    }

    [Theory]
    [InlineData(12, 3, "46", "prompt metadata")]
    [InlineData(12, 12, "24", "child parameter scope")]
    [InlineData(12, 4, "24", "child parameter scope")]
    public void LinkedSavedParametersRejectAContradictoryMirrorOrChildIdentity(int firstChild, int secondChild,
        string mirror, string reason) {
        var failure = Assert.Throws<ReportException>(() => ReadLinkedCapture([firstChild, secondChild], mirror));
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
        Assert.Contains(reason, failure.Message);
    }

    [Theory]
    [InlineData(1, "true", true)]
    [InlineData(0, "false", false)]
    [InlineData(1, "false", null)]
    [InlineData(2, "true", null)]
    public void CapturedYesOrNoValueMustAgreeWithItsPromptCopy(int stored, string mirror, bool? expected) {
        byte[] xml = Encoding.UTF8.GetBytes(Mirror(mirror));
        byte[] source = SavedParameters(ParameterRecord(0x0031, 2, [.. Dword(4), 8, .. Word(0), .. Word(1), .. Dword(2), .. Word(stored),
            .. Word(0), .. Word(0), .. Word(1), .. Word(1), .. Dword(xml.Length), .. xml, .. Word(0)]));
        IReadOnlyList<ReportParameter> Read() => CrystalSavedReportParameters.Read(source, [new ReportParameter("Open", typeof(bool))],
            [new CrystalParameterBinding(4, false)], new LegacyImportLimits(), default);

        if (expected is null) Assert.Throws<ReportException>(Read);
        else Assert.Equal<object?>(expected, Assert.Single(Read()).SavedValue?.Value);
    }

    [Fact]
    public void SavedNumericThresholdCanOnlyBeReplayedAtItsCapturedValue() {
        var selection = new ReportRecordSelection.NumberAtLeastParameter("Items.Price", "Minimum");
        IReadOnlyList<ReportParameter> Read(string name) => CrystalSavedReportParameters.Read(
            SavedParameters(SavedNumber(8, 24, Mirror(24))), [new ReportParameter(name, typeof(double))],
            [new CrystalParameterBinding(8, false)], new LegacyImportLimits(), default, fixedSelection: selection);
        var parameters = Read("Minimum");
        var options = new ReportData();
        Assert.Equal(24d, options.Parameters.Snapshot(parameters, default)["Minimum"]);
        options.Parameters.Set("Minimum", 12d);
        var failure = Assert.Throws<ReportException>(() => options.Parameters.Snapshot(parameters, default));
        Assert.Equal("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED", failure.Code);
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", Assert.Throws<ReportException>(() => Read("Maximum")).Code);
    }

    [Fact]
    public void MixedRootCaptureBindsTextAndNumberByIdAndChecksThePromptMirror() {
        var parameters = ReadLinkedCapture([], "24", label: "Local");
        Assert.Equal(72d, parameters[0].SavedValue?.Value);
        Assert.Equal("24", parameters[1].SavedValue?.Value);
        Assert.True(parameters[1].SavedValue!.Value.IsFixed);
        var mismatch = Assert.Throws<ReportException>(() => ReadLinkedCapture([], "25", label: "Local"));
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", mismatch.Code);
        Assert.Contains("prompt metadata", mismatch.Message);
    }

    [Fact]
    public void StoredDisplayPromptsAreDefaultsAndCanBeOverridden() {
        var parameters = ReadLinkedCapture([], "24", display: true);
        var options = new ReportData();
        Assert.Equal("24", options.Parameters.Snapshot(parameters, default)["ObjectId"]);
        options.Parameters.Set("DocKey", 8d);
        options.Parameters.Set("ObjectId", "custom");
        var supplied = options.Parameters.Snapshot(parameters, default);
        Assert.Equal(8d, supplied["DocKey"]);
        Assert.Equal("custom", supplied["ObjectId"]);
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED",
            Assert.Throws<ReportException>(() => ReadLinkedCapture([], "25", display: true)).Code);
    }

    [Fact]
    public void SavedChildCopiesBindByLinkAndKeepBothCapturesFixed() {
        var parameters = ReadMirroredChild();
        var options = new ReportData();
        var values = options.Parameters.Snapshot(parameters, default);
        Assert.Equal(7d, values["Account"]);
        Assert.Equal(31d, values["Region"]);
        foreach (var parameter in parameters) {
            var changed = new ReportData();
            changed.Parameters.Set(parameter.Name, 12d);
            Assert.Equal("REPORT_SAVED_PARAMETER_REFRESH_REQUIRED",
                Assert.Throws<ReportException>(() => changed.Parameters.Snapshot(parameters, default)).Code);
        }
    }

    [Theory]
    [InlineData("unknown child")]
    [InlineData("duplicate")]
    [InlineData("alias")]
    [InlineData("mismatch")]
    [InlineData("no prompt")]
    [InlineData("source id")]
    [InlineData("missing link")]
    public void UnmatchedChildParameterSourcesPreventSavedReplay(string damage) =>
        Assert.Equal("CRYSTAL_SAVED_PARAMETER_REFRESH_REQUIRED", Assert.Throws<ReportException>(() => ReadMirroredChild(damage)).Code);

    private static IReadOnlyList<ReportParameter> ReadMirroredChild(string damage = "") {
        byte[] source = [
            .. ParameterRecord(0x003b, 1, [.. new byte[6], .. Word(4), .. Word(1), .. Word(0)]),
            .. ParameterRecord(0x0030, 1, [.. Dword(0), .. Word(4), .. Word(2), .. new byte[11], 1]),
            .. SavedNumber(22, 31), .. SavedNumber(damage == "duplicate" ? 22 : 13, damage == "mismatch" ? 6 : 7),
            .. ParameterRecord(0x0077, 1, new byte[4]), .. ParameterRecord(0x0033, 1, []), .. ParameterRecord(0x003c, 1, [])
        ];
        static CrystalSubreportLink Link(string name, int ordinal, int identifier) =>
            new(CrystalLinkSourceKind.Parameter, "?" + name, ordinal, name, CrystalSavedFieldType.Number,
                identifier, "Linked" + name, CrystalSavedFieldType.Number);
        var child = new CrystalSubreportInvocation(new ReportSubreportSite(ReportBandKind.PageHeader, "Heading", 1, "Labels"),
            damage == "unknown child" ? 5 : 4, "Child", [Link("Account", 0, 13),
                Link(damage == "alias" ? "Other" : "Region", 1, damage == "missing link" ? 23 : 22)]);
        byte[] capture = CapturedScopes(source, damage == "source id" ? 0 : 1, [4],
            SavedNumber(8, 7, Mirror(7)), SavedNumber(9, 31, damage == "no prompt" ? null : Mirror(31)));
        return CrystalSavedReportParameters.Read(capture, [new ReportParameter("Account", typeof(double)), new ReportParameter("Region", typeof(double))],
            [new CrystalParameterBinding(8, true), new CrystalParameterBinding(9, false)], new LegacyImportLimits(), default,
            emptyChildScopes: [4], invocations: [child]);
    }

    private static IReadOnlyList<ReportParameter> ReadLinkedCapture(int[] childIds, string mirror, string? label = null, bool display = false) {
        byte[] xml = Encoding.UTF8.GetBytes(Mirror(mirror));
        byte[] text = ParameterRecord(0x0031, 2, [.. Dword(4), 11, .. Word(0), .. Word(1), .. Dword(3), .. Dword(3),
            (byte)'2', (byte)'4', 0, .. Word(0), .. Word(0), .. Word(1), .. Word(1), .. Dword(xml.Length), .. xml,
            .. Word(label is null ? 0 : 1), .. label is null ? [] : Name(label)]);
        byte[] source = display ? CapturedScopes([], 1, [], text, SavedNumber(3, 72, Mirror(72)))
            : SavedParameterStream(childIds, text, SavedNumber(3, 72));
        return CrystalSavedReportParameters.Read(source,
            [new ReportParameter("DocKey", typeof(double)), new ReportParameter("ObjectId", typeof(string))],
            [new CrystalParameterBinding(3, !display), new CrystalParameterBinding(4, !display)], new LegacyImportLimits(),
            default, emptyChildScopes: childIds.Length == 0 ? null : [3, 12], displayPair: display);
    }

    private static IReadOnlyList<ReportParameter> ReadSavedCommand(byte[] source, bool commandBinding = true,
        bool stringCommandProfile = true, LegacyImportLimits? limits = null, IReadOnlyList<int>? emptyChildScopes = null) =>
        CrystalSavedReportParameters.Read(source,
            new[] { new ReportParameter("Account", typeof(string), maxLength: 12) },
            new[] { new CrystalParameterBinding(6, commandBinding) }, limits ?? new LegacyImportLimits(), default,
            stringCommandProfile, emptyChildScopes);

    private static byte[] SavedCommand(int identifier = 6, int size = 9, int promptingInfo = 0) => SavedParameters(
        ParameterRecord(0x0031, 2, [.. Dword(identifier), 11, .. Word(0), .. Word(1), .. Dword(size), .. Dword(9),
            .. Encoding.ASCII.GetBytes("Account7"), 0, .. Word(0), .. Word(0), .. Word(1), .. Word(promptingInfo), .. Word(0)]));

    private static object?[] PrintedValues(PreparedReport prepared) => Assert.Single(prepared.Run().Pages).Items
        .OfType<PlacedReportText>().Select(item => item.ScalarValue).ToArray();

    private static IReadOnlyList<ReportParameter> ReadSavedParameters(byte[] source, LegacyImportLimits? limits = null,
        int commandId = 0, int languageId = 1, IReadOnlyList<int>? emptyChildScopes = null) =>
        CrystalSavedReportParameters.Read(source, new[] {
            new ReportParameter("Document", typeof(double)), new ReportParameter("Language", typeof(double))
        }, new[] { new CrystalParameterBinding(commandId, true), new CrystalParameterBinding(languageId, false) },
            limits ?? new LegacyImportLimits(), default, emptyChildScopes: emptyChildScopes);

    private static byte[] SavedParameters(params byte[][] values) => SavedParameterStream([], values);

    private static byte[] SavedParameterStream(int[] childIds, params byte[][] values) =>
        CapturedScopes([], 0, childIds, values);

    private static byte[] CapturedScopes(byte[] childSource, int rootId, int[] childIds, params byte[][] values) => [
        .. Record(0x012f, Word(childSource.Length == 0 ? 1 : 2), new byte[4]), .. childSource,
        .. ParameterRecord(0x003b, 1, [.. Word(rootId), .. Word(1), .. Word(childIds.Length + 1), .. Word(0)]),
        .. ParameterRecord(0x0030, 1, [.. Word(1), .. Word(values.Length), .. new byte[12]]),
        .. values.SelectMany(value => value), .. ParameterRecord(0x0077, 1, new byte[4]),
        .. ParameterRecord(0x0033, 1, []),
        .. childIds.SelectMany(id => (byte[])[
            .. ParameterRecord(0x0030, 1, [.. Word(0), .. Word(0), .. Word(id), .. new byte[14]]),
            .. ParameterRecord(0x0077, 1, new byte[4]), .. ParameterRecord(0x0033, 1, [])
        ]),
        .. ParameterRecord(0x003c, 1, []), .. Record(0x0130)
    ];

    private static byte[] SavedNumber(int ordinal, double value, string? mirror = null, bool hasLabelMarker = true) {
        byte[] xml = mirror is null ? [] : Encoding.UTF8.GetBytes(mirror);
        return ParameterRecord(0x0031, 2, [.. Dword(ordinal), 6, .. Word(0), .. Word(1), .. NumberChoice(value),
            .. Word(0), .. Word(0), .. Word(1), .. Word(mirror is null ? 0 : 1),
            .. (mirror is null ? Array.Empty<byte>() : [.. Dword(xml.Length), .. xml]),
            .. (hasLabelMarker ? Word(0) : Array.Empty<byte>())]);
    }

    private static byte[] ParameterRecord(ushort tag, byte schema, byte[] payload) {
        byte[] record = Record(tag, payload);
        record[3] = schema;
        return record;
    }

    private static string Mirror(double value) => Mirror(value.ToString(CultureInfo.InvariantCulture));

    private static string Mirror(string value) => """
        <CRMetaObjects xmlns="http://www.crystaldecisions.com/report" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
          <MetaObject><Object xsi:type="Values"><Value xsi:type="DiscreteValue"><IsNull>false</IsNull><Value>
        """ + value + "</Value></Value></Object></MetaObject></CRMetaObjects>";
}
