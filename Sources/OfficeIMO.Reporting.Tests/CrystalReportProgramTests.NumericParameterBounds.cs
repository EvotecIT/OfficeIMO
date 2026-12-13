using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(8, 8, 24, true)]
    [InlineData(9, 7, 24, false)]
    [InlineData(8, 9, 24, false)]
    [InlineData(8, 8, 25, false)]
    public void ModernPromptTextCanOnlyAliasTheWholeValuesSpan(int start, int length, int streamLength, bool valid) {
        byte[] directory = [.. Dword(0), .. Dword(8), .. Dword(8), .. Dword(8), .. Dword(16), .. Dword(8),
            .. Dword(start), .. Dword(length)];
        void Parse(bool modern) => CrystalParameterReader.ReadPromptDirectory(
            new CrystalRecordReader(directory), streamLength, isVersionEleven: false, allowSharedText: modern);
        Assert.Throws<ReportException>(() => Parse(false));
        if (valid) Parse(true);
        else Assert.Throws<ReportException>(() => Parse(true));
    }

    [Theory]
    [InlineData(true, 16, 8, 24, 0, 24, true)]
    [InlineData(false, 16, 8, 24, 4, 28, true)]
    [InlineData(true, 15, 8, 24, 0, 23, false)]
    [InlineData(false, 16, 8, 23, 4, 27, false)]
    [InlineData(false, 16, 8, 24, -1, 23, false)]
    [InlineData(false, 16, 8, 24, 4, 29, false)]
    public void PromptDirectoryRequiresContiguousChoiceAndTextSpans(bool compact, int choicesStart, int choicesLength,
        int textStart, int textLength, int streamLength, bool valid) {
        byte[] directory = [.. Dword(0), .. Dword(8), .. Dword(8), .. Dword(8), .. Dword(choicesStart), .. Dword(choicesLength),
            .. compact ? Array.Empty<byte>() : [.. Dword(textStart), .. Dword(textLength)]];
        void Parse() => CrystalParameterReader.ReadPromptDirectory(new CrystalRecordReader(directory), streamLength, compact);
        if (valid) Parse();
        else if (textLength < 0) Assert.Throws<InvalidDataException>(Parse);
        else Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", Assert.Throws<ReportException>(Parse).Code);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void NativeNumericParameterEnforcesItsAuthoredBounds(bool command) {
        using var native = BoundedNumericCommandReport(-2.25, 12.5, command);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, "Item");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var plan = definition.Compile(ReportOutputs.Pdf);

        foreach (double value in new[] { -2.25, 5.75, 12.5 }) {
            options.Parameters.Set("Amount", value);
            Assert.Equal(value, Assert.Single(PrintedValues(plan.Prepare(options))));
        }
        foreach (double value in new[] { -2.251, 12.501 }) {
            options.Parameters.Set("Amount", value);
            var failure = Assert.Throws<ReportException>(() => plan.Prepare(options));
            Assert.Equal("REPORT_PARAMETER_RANGE", failure.Code);
            Assert.Equal("Amount", failure.Location);
        }

        using var editable = new MemoryStream();
        var conversion = RdlReport.Save(definition, editable, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PARAMETER_LIMITS"
            && item.Location == "Amount" && item.LossKind == OfficeConversionLossKind.Omission);
        using var strict = new MemoryStream();
        byte[] existing = [1, 2, 3];
        strict.Write(existing, 0, existing.Length);
        strict.Position = 0;
        var refused = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, strict, OfficeConversionLossPolicy.Block));
        Assert.Contains(refused.Report.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_PARAMETER_LIMITS"
            && item.Location == "Amount");
        Assert.Equal(existing, strict.ToArray());
    }

    [Theory]
    [InlineData(12.5, -2.25)]
    [InlineData(double.NaN, 12.5)]
    [InlineData(-2.25, double.PositiveInfinity)]
    public void NativeNumericCommandParameterRejectsInvalidAuthoredBounds(double minimum, double maximum) {
        using var native = BoundedNumericCommandReport(minimum, maximum);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.Contains("Numeric parameter bounds", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void NativeNumericCommandParameterRemainsBoundedWithAnIndependentHeaderChild() {
        using var native = IndependentChildContainer(onDemand: false, includeSavedChild: false, out _, positioned: true,
            underlaidHeaderLeft: 3200, parentParameter: LanguageParameter("Amount", 0, command: true, bounds: (1, 14)));
        var (definition, _) = CrystalReportImport.LoadReport(native, new byte[16], useSavedData: false, 240);
        using var parent = HeaderChildRows(19);
        using var child = HeaderChildRows(42);
        int requests = 0;
        var options = new ReportRunOptions {
            Culture = CultureInfo.InvariantCulture,
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = parent },
            SubreportResolver = (request, _) => {
                Assert.Empty(request.Parameters);
                requests++;
                return child;
            }
        };
        var plan = definition.Compile(ReportOutputs.Pdf);
        options.Parameters.Set("Amount", 14d);
        Assert.Equal(new object?[] { "42.00", "19.00" }, PrintedValues(plan.Prepare(options)));
        options.Parameters.Set("Amount", 15d);
        Assert.Equal("REPORT_PARAMETER_RANGE", Assert.Throws<ReportException>(() => plan.Prepare(options)).Code);
        Assert.Equal(1, requests);
    }

    private static MemoryStream BoundedNumericCommandReport(double minimum, double maximum, bool command = true) {
        byte[] content = [.. DeclarativeDefinition(
                additionalParameter: LanguageParameter("Amount", 1, command: command, bounds: (minimum, maximum), compactScalar: !command),
                extraFormulas: Calculated("PrintAmount", "If {?Amount} >= 0 Then {?Amount} Else {?Amount}",
                    CrystalSavedFieldType.Number, false, false, [Reference("?Amount", 5, 1)])),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                displayedDetail: ("@PrintAmount", 7, true, null))];
        return BlankSectionReport(content);
    }
}
