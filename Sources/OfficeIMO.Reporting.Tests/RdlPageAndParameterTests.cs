using System.Data;
using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;
using OfficeIMO.Reporting.Word;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

/// <summary>Report parameters, page headers and footers, embedded pictures and expressions in RDL.</summary>
public sealed class RdlPageAndParameterTests {
    [Theory]
    [InlineData("=\"Region: \" & Parameters!Region.Value & vbCrLf & 2", "Region: East\n2")]
    [InlineData("=Parameters!Region.Label", "Eastern region")]
    [InlineData("=Join(Parameters!Codes.Value, \", \") & \" of \" & Parameters!Codes.Count", "1, 3 of 2")]
    [InlineData("=IIf(Sum(Fields!Amount.Value) >= 3 And Not IsNothing(Parameters!Region.Value), \"large \"\"sum\"\"\", \"small\")", "large \"sum\"")]
    [InlineData("=iif(Parameters!Region.Value = \"east\" Or 1 > 2, 1, (1.5))", "1.5")]
    [InlineData("=Format(Parameters!From.Value, \"yyyy-MM-dd\") & \" \" & Parameters!From.Value", "2026-03-01 03/01/2026")]
    [InlineData("=Format(Sum(Fields!Amount.Value), \"0.00\")", "3.00")]
    [InlineData("=IIf(9007199254740993 = 9007199254740992, \"same\", \"different\")", "different")]
    [InlineData("=Parameters!Note.Value & IsNothing(Parameters!Note.Value)", "True")]
    public void ExpressionsCombineFieldsParametersAndConditions(string expression, string expected) {
        var report = Load(body: Textbox("Text", expression));

        Assert.Equal(expected, Assert.Single(Pages(report, Data(1, 2))[0]));
    }

    [Theory]
    [InlineData("=Globals!PageNumber")]
    [InlineData("=Parameters!Codes.Value")]
    [InlineData("=Code.Twice(2)")]
    [InlineData("=Fields!Amount.Value + 1")]
    [InlineData("=\"open")]
    [InlineData("=9223372036854775808")]
    [InlineData("=Format(Parameters!From.Value, \"Short Date\")")]
    [InlineData("=Format(1, \"D999999999\")")]
    public void AnExpressionOutsideTheProfileBlocksTheLayoutOnly(string expression) {
        var report = Load(body: Textbox("Text", expression));

        Assert.Equal("RDL_UNSUPPORTED", Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf)).Code);
        report.Compile(ReportOutputs.Csv);
    }

    [Fact]
    public void AFooterHiddenOnTheFirstPageGrowsOnLaterPages() {
        string lines = string.Join(" & vbCrLf & ", Enumerable.Repeat("\"x\"", 12));
        var report = Load(Rows(), Band("PageFooter", Textbox("F", "=IIf(Globals!PageNumber = 1, \"x\", " + lines + ")", "<CanGrow>true</CanGrow>"), false, true));
        var pages = Pages(report, Data(Enumerable.Range(0, 60).Cast<object>().ToArray()));

        Assert.DoesNotContain(pages[0], text => text.Contains('x'));
        Assert.Equal(12, Assert.Single(pages[1], text => text.Contains('x')).Count(letter => letter == 'x'));
    }

    [Fact]
    public void ACultureChangedBetweenSavesFormatsTheNextOne() {
        var report = Load(body: Textbox("Text", "=1.5 & \"\"")).WithData(Data(1));
        var culture = new CultureInfo("en-US");
        string Html(CultureInfo culture) {
            using var stream = new MemoryStream();
            report.SaveAsHtml(stream, options: new ReportHtmlExportOptions { Culture = culture });
            return System.Text.Encoding.UTF8.GetString(stream.ToArray());
        }

        Assert.Contains("1.5", Html(culture), StringComparison.Ordinal);
        var original = CultureInfo.ReadOnly((CultureInfo)culture.Clone());
        culture.NumberFormat.NumberDecimalSeparator = "~";
        Assert.Contains("1~5", Html(culture), StringComparison.Ordinal);

        // Read-only cultures with one name compare as equal even when their formats differ.
        Assert.Contains("1.5", Html(original), StringComparison.Ordinal);
        Assert.Contains("1~5", Html(CultureInfo.ReadOnly(culture)), StringComparison.Ordinal);
    }

    [Fact]
    public void AVeryLongOrDeepExpressionIsReadWithoutExhaustingTheStack() {
        string wide = "=IIf(" + string.Join(" Or ", Enumerable.Repeat("1 = 2", 20_000)) + ", \"yes\", \"no\")";
        Assert.Equal("no", Assert.Single(Pages(Load(body: Textbox("Text", wide)), Data(1))[0]));

        var deep = Load(body: Textbox("Text", "=" + new string('(', 20_000) + "1" + new string(')', 20_000)));
        Assert.Equal("RDL_UNSUPPORTED", Assert.Throws<ReportException>(() => deep.Compile(ReportOutputs.Pdf)).Code);
    }

    [Fact]
    public void ParametersCarryTypesDefaultsAndChoices() {
        var report = Load(body: Textbox("Text", "=Parameters!Region.Value & Parameters!Required.Value"));
        var parameters = report.Parameters.ToDictionary(parameter => parameter.Name);

        Assert.Equal(new[] { typeof(string), typeof(int), typeof(DateTime), typeof(string), typeof(double) },
            report.Parameters.Select(parameter => parameter.ValueType));
        Assert.Equal(new[] { "East", "West" }, parameters["Region"].Choices.Select(choice => choice.Value));
        Assert.Equal("Region", parameters["Region"].Prompt);
        Assert.True(parameters["Region"].IsOptional);
        Assert.True(parameters["Codes"].AllowsMultipleValues);
        Assert.False(parameters["Required"].IsOptional);

        Assert.Equal("REPORT_PARAMETER_MISSING", Failure(Data(1)));
        Assert.Equal("REPORT_PARAMETER_RANGE", Failure(Data(1), ("Required", 2), ("Region", "North")));
        Assert.Equal("REPORT_PARAMETER_TYPE", Failure(Data(1), ("Required", 2), ("Region", null)));
        Assert.Equal("REPORT_PARAMETER_UNKNOWN", Failure(Data(1), ("Required", 2), ("Area", "North")));
        Assert.Equal("West2", Assert.Single(Pages(report, Data(1), ("Required", 2), ("Region", "West"))[0]));

        string Failure(ReportData data, params (string, object?)[] values) =>
            Assert.Throws<ReportException>(() => Pages(report, data, values)).Code;
    }

    [Fact]
    public void AParameterTheLayoutDoesNotUseCanBeLeftOut() {
        Assert.True(Load(body: Textbox("Text", "Static")).Parameters.All(parameter => parameter.IsOptional));
    }

    [Theory]
    [InlineData(true, true, "H1 H2 H3", "F1 F2 F3")]
    [InlineData(false, true, "H2 H3", "F2 F3")]
    [InlineData(true, false, "H1 H2", "F1 F2")]
    [InlineData(false, false, "H2", "F2")]
    public void HeadersAndFootersFollowTheFirstAndLastPageSettings(bool first, bool last, string headers, string footers) {
        string band(string prefix) => Textbox(prefix, $"=\"{prefix}\" & Globals!PageNumber");
        var report = Load(Rows(), Band("PageHeader", band("H"), first, last) + Band("PageFooter", band("F"), first, last));

        var pages = Pages(report, Data(Enumerable.Range(1, 90).Cast<object>().ToArray()));

        Assert.Equal(3, pages.Count);
        Assert.Equal(headers, string.Join(" ", pages.SelectMany(page => page).Where(text => text[0] == 'H')));
        Assert.Equal(footers, string.Join(" ", pages.SelectMany(page => page).Where(text => text[0] == 'F')));
    }

    [Theory]
    [InlineData(true, false, "H")]
    [InlineData(false, true, "F")]
    public void ASinglePageTakesTheHeaderFromTheFirstSettingAndTheFooterFromTheLast(bool first, bool last, string expected) {
        var report = Load("", Band("PageHeader", Textbox("H", "H"), first, last) + Band("PageFooter", Textbox("F", "F"), first, last));

        Assert.Equal(expected, Assert.Single(Pages(report, Data())[0]));
    }

    [Fact]
    public void AGrowingHeaderWithAPageTotalPushesTheBodyDownAndSurvivesSaving() {
        const string header = "=\"A title that is far too long for one line of this box\" & \" \" & Globals!PageNumber & \" of \" & Globals!TotalPages";
        var report = Load(Rows(), Band("PageHeader", Textbox("Title", header, "<CanGrow>true</CanGrow>", width: "0.7in"), true, true)
            + Band("PageFooter", Picture("FitProportional"), true, true));
        var rows = Enumerable.Range(1, 90).Cast<object>().ToArray();

        var result = Run(report, Data(rows));

        Assert.Equal(new[] { "1 of 3", "2 of 3", "3 of 3" }, result.Pages.Select(page => Texts(page)[0]).Select(text => text.Substring(text.Length - 6)));
        foreach (var page in result.Pages) {
            var title = page.Items.OfType<PlacedReportText>().First();
            Assert.True(title.Rectangle.Height > 72);
            Assert.Equal(title.Rectangle.Top + title.Rectangle.Height, page.Items.OfType<PlacedReportText>().Skip(1).First().Rectangle.Top, 3);
            // The 2 by 1 picture keeps its proportions inside the one inch square.
            var picture = Assert.Single(page.Items.OfType<PlacedReportImage>()).Rectangle;
            Assert.Equal(72, picture.Width, 3);
            Assert.Equal(36, picture.Height, 3);
        }

        using var saved = new MemoryStream();
        report.SaveAsRdl(saved);
        string written = Encoding.UTF8.GetString(saved.ToArray());
        Assert.Contains("<InitialPageName>Sales</InitialPageName>", written);
        Assert.Contains("<KeepTogether>true</KeepTogether>", written);
        saved.Position = 0;
        var restored = RdlReport.Load(saved);
        Assert.Equal(report.Parameters.Select(parameter => parameter.Name), restored.Parameters.Select(parameter => parameter.Name));
        Assert.Equal(result.Pages.Select(page => string.Join("|", Texts(page))), Run(restored, Data(rows)).Pages.Select(page => string.Join("|", Texts(page))));
    }

    [Fact]
    public void AReportWithParametersAndPageFurnitureSavesAsPdfHtmlAndWord() {
        var report = Load(Rows(), Band("PageHeader", Textbox("H", "=\"Sales for \" & Parameters!Region.Label"), true, true)
            + Band("PageFooter", Picture("Fit") + Textbox("F", "=\"Page \" & Globals!PageNumber & \" of \" & Globals!TotalPages", left: "2in"), true, true));
        var rows = Data(Enumerable.Range(1, 50).Cast<object>().ToArray());
        using var pdf = new MemoryStream();
        using var html = new MemoryStream();
        using var word = new MemoryStream();

        report.WithData(rows).SaveAsPdf(pdf);
        report.WithData(rows).SaveAsHtml(html);
        report.WithData(rows).SaveAsWord(word);

        using var document = PdfDocument.Load(pdf.ToArray());
        string text = document.ExtractText();
        Assert.Contains("Sales for Eastern region", text);
        Assert.Contains("Page 2 of 2", text);
        Assert.Contains("Eastern region", Encoding.UTF8.GetString(html.ToArray()));
        Assert.True(word.Length > 0);
    }

    [Theory]
    [InlineData("<Source>External</Source><Value>https://example.com/logo.png</Value><Sizing>Fit</Sizing>", "RDL_UNSUPPORTED")]
    [InlineData("<Source>Embedded</Source><Value>Logo</Value>", "RDL_UNSUPPORTED")]
    [InlineData("<Source>Embedded</Source><Value>Missing</Value><Sizing>Fit</Sizing>", "RDL_IMAGE_UNKNOWN")]
    public void OnlyEmbeddedPicturesThatFitTheirBoxAreRead(string picture, string code) {
        var failure = Assert.Throws<ReportException>(() => Load(
            $"<Image Name=\"Logo\">{picture}<Height>1in</Height><Width>1in</Width></Image>").Compile(ReportOutputs.Pdf));

        Assert.Equal(code, failure.Code);
    }

    private static ReportResult Run(ReportDocument report, ReportData data, params (string Name, object? Value)[] parameters) {
        data.Culture = CultureInfo.InvariantCulture;
        foreach (var (name, value) in parameters) data.Parameters.Set(name, value);
        return report.Compile(ReportOutputs.Pdf).Prepare(data).Run();
    }

    private static List<string[]> Pages(ReportDocument report, ReportData data, params (string Name, object? Value)[] parameters) =>
        Run(report, data, parameters).Pages.Select(Texts).ToList();

    private static string[] Texts(ReportPage page) => page.Items.OfType<PlacedReportText>().Select(item => item.Value).ToArray();

    private static ReportData Data(params object[] amounts) {
        var table = new DataTable();
        table.Columns.Add("Amount", typeof(int));
        foreach (object amount in amounts) table.Rows.Add(amount);
        return new ReportData(table);
    }

    private static string Band(string name, string items, bool first, bool last) =>
        $"<{name}><Height>1in</Height><PrintOnFirstPage>{(first ? "true" : "false")}</PrintOnFirstPage>"
        + $"<PrintOnLastPage>{(last ? "true" : "false")}</PrintOnLastPage><ReportItems>{items}</ReportItems></{name}>";

    private static string Textbox(string name, string value, string settings = "", string width = "5in", string left = "0in") => $"""
        <Textbox Name="{name}">{settings}<KeepTogether>true</KeepTogether>
          <Paragraphs><Paragraph><TextRuns><TextRun><Value>{System.Security.SecurityElement.Escape(value)}</Value></TextRun></TextRuns></Paragraph></Paragraphs>
          <Left>{left}</Left><Height>0.25in</Height><Width>{width}</Width>
        </Textbox>
        """;

    private static string Picture(string sizing) =>
        $"<Image Name=\"Picture\"><Source>Embedded</Source><Value>Logo</Value><Sizing>{sizing}</Sizing><Height>1in</Height><Width>1in</Width></Image>";

    private static string Rows() => $"""
        <Tablix Name="Amounts">
          <TablixBody>
            <TablixColumns><TablixColumn><Width>3in</Width></TablixColumn></TablixColumns>
            <TablixRows><TablixRow><Height>0.25in</Height><TablixCells><TablixCell><CellContents>
              <Textbox Name="Amount"><Paragraphs><Paragraph><TextRuns><TextRun><Value>=Fields!Amount.Value</Value></TextRun></TextRuns></Paragraph></Paragraphs></Textbox>
            </CellContents></TablixCell></TablixCells></TablixRow></TablixRows>
          </TablixBody>
          <TablixColumnHierarchy><TablixMembers><TablixMember /></TablixMembers></TablixColumnHierarchy>
          <TablixRowHierarchy><TablixMembers><TablixMember><Group Name="Details" /></TablixMember></TablixMembers></TablixRowHierarchy>
          <DataSetName>Data</DataSetName><Height>0.25in</Height><Width>3in</Width>
        </Tablix>
        """;

    private static ReportDocument Load(string body, string page = "") {
        byte[] logo = OfficePngWriter.Encode(new OfficeRasterImage(2, 1));
        string items = body.Length == 0 ? "" : $"<ReportItems>{body}</ReportItems>";
        string definition = $"""
            <Report xmlns="http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition">
              <InitialPageName>Sales</InitialPageName>
              <EmbeddedImages><EmbeddedImage Name="Logo"><MIMEType>image/png</MIMEType><ImageData>{Convert.ToBase64String(logo)}</ImageData></EmbeddedImage></EmbeddedImages>
              <ReportParameters>
                <ReportParameter Name="Region"><DataType>String</DataType><Prompt>Region</Prompt>
                  <DefaultValue><Values><Value>East</Value></Values></DefaultValue>
                  <ValidValues><ParameterValues>
                    <ParameterValue><Value>East</Value><Label>Eastern region</Label></ParameterValue>
                    <ParameterValue><Value>="West"</Value></ParameterValue>
                  </ParameterValues></ValidValues></ReportParameter>
                <ReportParameter Name="Codes"><DataType>Integer</DataType><MultiValue>true</MultiValue>
                  <DefaultValue><Values><Value>1</Value><Value>=3</Value></Values></DefaultValue></ReportParameter>
                <ReportParameter Name="From"><DataType>DateTime</DataType>
                  <DefaultValue><Values><Value>2026-03-01</Value></Values></DefaultValue></ReportParameter>
                <ReportParameter Name="Note"><DataType>String</DataType><Nullable>true</Nullable></ReportParameter>
                <ReportParameter Name="Required"><DataType>Float</DataType>
                  <DefaultValue><Values><Value>=Today()</Value></Values></DefaultValue></ReportParameter>
              </ReportParameters>
              <DataSets><DataSet Name="Data"><Fields><Field Name="Amount"><DataField>Amount</DataField></Field></Fields></DataSet></DataSets>
              <ReportSections><ReportSection>
                <Body>{items}<Height>0.25in</Height></Body><Width>6in</Width>
                <Page>{page}<PageHeight>11in</PageHeight><PageWidth>8.5in</PageWidth></Page>
              </ReportSection></ReportSections>
            </Report>
            """;
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(definition));
        return RdlReport.Load(source);
    }
}
