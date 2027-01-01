using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeSummaryTitleRepeatsInThePhysicalPageHeader() {
        const string title = "=Delivery for \"North\"";
        byte[] contents = [.. DeclarativeDefinition(), .. RecordScopedPageLayout(
            headerName: "Report Title", headerPool: 3, headerIndex: 6, conditionalPageHeader: false, includeReportFooter: false)];
        byte[] summary = OfficeOlePropertySetWriter.CreatePropertySet((OfficeOlePropertySetWriter.SummaryInformationFormatId,
            OfficeOlePropertySetWriter.CreateSection([OfficeOleProperty.String(2, title)])));
        using var source = new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)),
            new OfficeCompoundStream("PromptManager", new byte[16]),
            new OfficeCompoundStream(OfficeOlePropertySetWriter.SummaryInformationStreamName, summary)
        ]));
        var inspected = CrystalReport.ReadDefinition(source);
        Assert.Equal(title, inspected.Properties?.Title);
        Assert.Null(inspected.Properties!.Modified);
        source.Position = 0;
        var (definition, _) = CrystalReport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        for (short i = 1; i <= 5; i++) rows.Rows.Add(i, $"Order {i}");
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(options).Run();

        using var pdf = new MemoryStream();
        result.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        Assert.Collection(rendered.Pages,
            first => Assert.Equal(new[] { title, "Order 1", "Order 2" }, Lines(first.ExtractText())),
            second => Assert.Equal(new[] { title, "Order 3", "Order 4" }, Lines(second.ExtractText())),
            last => Assert.Equal(new[] { title, "Order 5" }, Lines(last.ExtractText())));

        using var rdl = new MemoryStream();
        ReportResultExports.SaveRdl(definition, rdl, OfficeLossPolicy.Report);
        rdl.Position = 0;
        var xml = XElement.Load(rdl);
        XNamespace ns = xml.Name.Namespace;
        var table = Assert.Single(xml.Descendants(ns + "Tablix"));
        var firstRow = table.Descendants(ns + "TablixRow").First();
        var value = Assert.Single(firstRow.Descendants(ns + "Value"), item => item.Value == title);
        Assert.Equal("Constant", (string?)value.Attribute("EvaluationMode"));
        var header = table.Element(ns + "TablixRowHierarchy")!.Element(ns + "TablixMembers")!.Elements(ns + "TablixMember").First();
        Assert.Equal("true", (string?)header.Element(ns + "RepeatOnNewPage"));
        Assert.Equal("After", (string?)header.Element(ns + "KeepWithGroup"));

        static string[] Lines(string text) => text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
    }
}
