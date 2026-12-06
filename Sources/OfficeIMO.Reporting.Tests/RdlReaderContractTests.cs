using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed class RdlReaderContractTests {
    public static TheoryData<object[], object> ExactSums => new() {
        { new object[] { 9_007_199_254_740_993L, 0 }, 9_007_199_254_740_993L },
        { new object[] { int.MaxValue, (short)1, (byte)1 }, 2_147_483_649L },
        { new object[] { 1, 2.5m }, 3.5m },
        { new object[] { 1UL, 2.5D }, 3.5D },
    };

    [Theory]
    [MemberData(nameof(ExactSums))]
    public void SumKeepsIntegerAndDecimalTotalsExact(object[] values, object expected) {
        var total = Assert.Single(Run(Definition(), values).Pages.Single().Items.OfType<PlacedReportText>());

        Assert.Equal(expected, total.ScalarValue);
    }

    [Theory]
    [InlineData(long.MaxValue, 1L)]
    [InlineData(ulong.MaxValue, 0UL)]
    public void SumReportsAnIntegerTotalOutsideTheResultRange(object first, object second) {
        var failure = Assert.Throws<ReportException>(() => Run(Definition(), first, second));

        Assert.Equal("RDL_SUM_OVERFLOW", failure.Code);
    }

    [Theory]
    [InlineData("<AutoRefresh>0</AutoRefresh>")]
    [InlineData("<ReportParametersLayout><GridLayoutDefinition><NumberOfColumns>4</NumberOfColumns><NumberOfRows>2</NumberOfRows></GridLayoutDefinition></ReportParametersLayout>")]
    [InlineData("<ConsumeContainerWhitespace>true</ConsumeContainerWhitespace>")]
    [InlineData("<EmbeddedImages />")]
    [InlineData("<CustomProperties><CustomProperty><Name>Owner</Name><Value>Finance</Value></CustomProperty></CustomProperties>")]
    [InlineData("<DataSchema>urn:totals</DataSchema><DataElementName>Totals</DataElementName>")]
    [InlineData("<rd:ReportUnitType>Inch</rd:ReportUnitType><rd:ReportID>6a1f0c3e-2b8a-4c55-9f43-1c3a0b6f2d10</rd:ReportID>")]
    [InlineData("<df:DefaultFontFamily>Arial</df:DefaultFontFamily>")]
    public void InertReportMetadataLoadsAndRendersTheSameOutput(string metadata) {
        var expected = Run(Definition(), 2, 3).Pages.Single().Items.OfType<PlacedReportText>().Select(item => item.Value);

        var result = Run(Definition(metadata), 2, 3);

        Assert.Equal(expected, result.Pages.Single().Items.OfType<PlacedReportText>().Select(item => item.Value));
    }

    [Theory]
    [InlineData("<Code>Public Function Twice(value As Integer) As Integer\nReturn value * 2\nEnd Function</Code>")]
    [InlineData("<CodeModules><CodeModule>System.Web, Version=4.0.0.0</CodeModule></CodeModules>")]
    [InlineData("<Variables><Variable Name=\"Rate\"><Value>=2</Value></Variable></Variables>")]
    [InlineData("<ReportParameters><ReportParameter Name=\"Region\"><DataType>String</DataType><Prompt>Region</Prompt></ReportParameter></ReportParameters>")]
    [InlineData("<df:DefaultFontFamily>Segoe UI</df:DefaultFontFamily>")]
    public void UnsupportedReportDeclarationsAreRejectedAtLoad(string declaration) {
        var failure = Assert.Throws<ReportException>(() => Load(Definition(declaration)));

        Assert.Equal("RDL_UNSUPPORTED", failure.Code);
    }

    [Fact]
    public void AStaticFieldCellOverAnEmptyDatasetRendersBlank() {
        var cells = Run(Definition(items: Table))
            .Pages.Single().Items.OfType<PlacedReportText>().ToArray();

        Assert.Equal("", Assert.Single(cells).Value);
    }

    [Theory]
    [InlineData("<ConsumeContainerWhitespace>true</ConsumeContainerWhitespace>", 1)]
    [InlineData("<ConsumeContainerWhitespace>false</ConsumeContainerWhitespace>", 2)]
    [InlineData("", 2)]
    public void AGrowingTableConsumesTrailingBodyWhitespaceOnlyWhenRequested(string setting, int pages) {
        // The table is designed 0.5in tall with 9.5in of body whitespace below it, then grows by 9.75in.
        var result = Run(Definition(setting, Table, bodyHeight: "10in"), Enumerable.Range(1, 40).Cast<object>().ToArray());

        Assert.Equal(pages, result.PageCount);
    }

    [Fact]
    public void ConsumingTrailingBodyWhitespaceSurvivesSavingAndTheExchangeDocument() {
        var definition = Load(Definition("<ConsumeContainerWhitespace>true</ConsumeContainerWhitespace>", Table, bodyHeight: "10in"));
        using var saved = new MemoryStream();
        RdlReport.Save(definition, saved);
        saved.Position = 0;

        foreach (var restored in new[] { RdlReport.Load(saved), RdlReport.ReadExchange(RdlReport.WriteExchange(definition)) }) {
            Assert.Equal(1, Run(restored, Enumerable.Range(1, 40).Cast<object>().ToArray()).PageCount);
        }
    }

    private static ReportResult Run(string definition, params object[] values) => Run(Load(definition), values);

    private static ReportResult Run(ReportDefinition definition, params object[] values) {
        var data = new DataTable();
        data.Columns.Add("Amount", typeof(object));
        foreach (object value in values) data.Rows.Add(value);
        return definition.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions {
            Culture = CultureInfo.InvariantCulture,
            Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Data"] = data },
        }).Run();
    }

    private static ReportDefinition Load(string definition) {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(definition));
        return RdlReport.Load(source);
    }

    private const string Table = """
        <Tablix Name="Amounts">
          <TablixBody>
            <TablixColumns><TablixColumn><Width>3in</Width></TablixColumn></TablixColumns>
            <TablixRows>
              <TablixRow><Height>0.25in</Height><TablixCells><TablixCell><CellContents>
                <Textbox Name="FirstAmount"><Paragraphs><Paragraph><TextRuns><TextRun><Value>=Fields!Amount.Value</Value></TextRun></TextRuns></Paragraph></Paragraphs></Textbox>
              </CellContents></TablixCell></TablixCells></TablixRow>
              <TablixRow><Height>0.25in</Height><TablixCells><TablixCell><CellContents>
                <Textbox Name="Amount"><Paragraphs><Paragraph><TextRuns><TextRun><Value>=Fields!Amount.Value</Value></TextRun></TextRuns></Paragraph></Paragraphs></Textbox>
              </CellContents></TablixCell></TablixCells></TablixRow>
            </TablixRows>
          </TablixBody>
          <TablixColumnHierarchy><TablixMembers><TablixMember /></TablixMembers></TablixColumnHierarchy>
          <TablixRowHierarchy><TablixMembers><TablixMember /><TablixMember><Group Name="Details" /></TablixMember></TablixMembers></TablixRowHierarchy>
          <DataSetName>Data</DataSetName>
          <Top>0in</Top><Left>0in</Left><Height>0.5in</Height><Width>3in</Width>
        </Tablix>
        """;

    private const string TotalTextbox = """
        <Textbox Name="Total">
          <Paragraphs><Paragraph><TextRuns><TextRun><Value>=Sum(Fields!Amount.Value)</Value></TextRun></TextRuns></Paragraph></Paragraphs>
          <Top>0in</Top><Left>0in</Left><Height>0.25in</Height><Width>3in</Width>
        </Textbox>
        """;

    private static string Definition(string metadata = "", string items = TotalTextbox, string bodyHeight = "0.5in") => $$"""
        <?xml version="1.0" encoding="utf-8"?>
        <Report xmlns="http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition"
                xmlns:rd="http://schemas.microsoft.com/SQLServer/reporting/reportdesigner"
                xmlns:df="http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition/defaultfontfamily"
                MustUnderstand="df">
          {{metadata}}
          <DataSets>
            <DataSet Name="Data">
              <Fields><Field Name="Amount"><DataField>Amount</DataField></Field></Fields>
            </DataSet>
          </DataSets>
          <ReportSections>
            <ReportSection>
              <Body>
                <ReportItems>
                  {{items}}
                </ReportItems>
                <Height>{{bodyHeight}}</Height>
              </Body>
              <Width>6in</Width>
              <Page><PageHeight>11in</PageHeight><PageWidth>8.5in</PageWidth></Page>
            </ReportSection>
          </ReportSections>
        </Report>
        """;
}
