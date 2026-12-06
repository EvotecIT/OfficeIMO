using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(false, "Exact,Zero,Lowercase,Blank label")]
    [InlineData(true, "Exact,Zero")]
    public void NativeFieldSelectionKeepsTheSameRowsInDataPrintAndRdl(bool withTextClause, string labels) {
        string predicate = "{Items.Code} = {Items.Other}" + (withTextClause ? " and {Items.Status} = \"STD\"" : "");
        using var source = NativeFieldSelectionReport(predicate, withTextClause);
        var (definition, _) = CrystalReportImport.LoadReport(source, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(int));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Columns.Add("Items.Other", typeof(int));
        rows.Columns.Add("Items.Status", typeof(string));
        rows.Rows.Add(7, "Exact", 7, "STD");
        rows.Rows.Add(7, "Different", 8, "STD");
        rows.Rows.Add(0, "Zero", 0, "STD");
        rows.Rows.Add(1, "Lowercase", 1, "std");
        rows.Rows.Add(2, "Blank label", 2, DBNull.Value);
        rows.Rows.Add(DBNull.Value, "Null pair", DBNull.Value, "STD");
        rows.Rows.Add(0, "Null right", DBNull.Value, "STD");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 9d);

        var prepared = definition.Compile(ReportOutputs.TabularXlsx | ReportOutputs.Pdf).Prepare(options);
        var result = prepared.Run();
        string[] expected = labels.Split(',');
        Assert.Equal(expected, Assert.Single(result.Tables).Rows.Cast<DataRow>().Select(row => Assert.IsType<string>(row["Items.Label"])));
        Assert.Equal(expected, result.Pages.SelectMany(page => page.Items).OfType<PlacedReportText>().Select(text => text.Value));
        Assert.Equal(7, rows.Rows.Count);

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        var xml = XDocument.Load(rdl);
        XNamespace ns = xml.Root!.Name.Namespace;
        var filter = Assert.Single(xml.Descendants(ns + "Filter"));
        string expression = filter.Element(ns + "FilterExpression")!.Value;
        Assert.Contains("Fields!Items_Code.Value", expression);
        Assert.Contains("Fields!Items_Other.Value", expression);
        Assert.Contains("IsNothing(", expression);
        Assert.Equal(withTextClause, expression.Contains("System.String.CompareOrdinal", StringComparison.Ordinal));
        Assert.Equal(withTextClause, expression.Contains("Fields!Items_Status.Value", StringComparison.Ordinal));
        Assert.Equal("true", Assert.Single(filter.Descendants(ns + "FilterValue")).Value);
    }

    [Theory]
    [InlineData("{Items.Code} = {Items.Missing}", false, 14, "Unlisted record selection field")]
    [InlineData("{Items.Code} = 7", false, 14, "Unused record selection field")]
    [InlineData("{Items.Code} = {Items.Other}", false, 11, "Unresolved selection parameter")]
    public void NativeFieldSelectionRejectsUnqualifiedRowBindings(string predicate, bool withTextClause, int producer, string reason) {
        using var source = NativeFieldSelectionReport(predicate, withTextClause, producer);
        var error = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(source, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", error.Code);
        Assert.Contains(reason, error.Message);
    }

    private static MemoryStream NativeFieldSelectionReport(string predicate, bool withTextClause, int producer = 14) {
        byte[][] references = [Reference("Items.Code", 0, 0), Reference("Items.Other", 0, 2),
            .. (withTextClause ? new[] { Reference("Items.Status", 0, 3) } : Array.Empty<byte[]>())];
        byte[] attributes = new byte[19];
        attributes[2] = 1;
        // The compound selection stores the active flag while the direct equality can omit it.
        if (withTextClause) attributes[10] = 1;
        byte[] selection = Record(0x0077, Record(0x0076,
            Record(0x0071, Name("Record Selection"), [8, 0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            Word(references.Length), references.SelectMany(reference => reference).ToArray(), FormulaSource(predicate), [1], attributes), new byte[4]);
        byte[] contents = [.. Record(0x0064, Word(producer), new byte[3]),
            .. DeclarativeDefinition(codeType: CrystalSavedFieldType.Int32, recordSelection: selection,
                extraFields: [.. Field("Other", CrystalSavedFieldType.Int32), .. Field("Status", CrystalSavedFieldType.String)],
                extraFormulas: Calculated("Source status", "{Items.Status}", CrystalSavedFieldType.String, hasFormula: false, hasField: true,
                    [Reference("Items.Status", 0, 3)])),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 6000)];
        return new MemoryStream(OfficeCompoundFileWriter.Write([
            new OfficeCompoundStream("Contents", DefinitionStream(contents)), new OfficeCompoundStream("PromptManager", new byte[16])
        ]));
    }
}
