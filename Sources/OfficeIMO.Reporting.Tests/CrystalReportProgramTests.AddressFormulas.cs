using System.Data;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void NativeAddressFormulaConcatenatesSelectedTextAndPreservesNullAndEmptyResults() {
        byte[] addressFields = [.. Field("City", CrystalSavedFieldType.String), .. Field("Region", CrystalSavedFieldType.String),
            .. Field("Postal", CrystalSavedFieldType.String)];
        byte[] address = Calculated("DeliveryAddress", """
            If Not IsNull({Items.Label}) And ('R' + 'o') & {Items.Region} = 'Rome' Then 'unit'
            Else (
                If IsNull({Items.City}) Then '' Else {Items.City} & ', ' &
                If IsNull({Items.Region}) Then '' Else {Items.Region} & ' ' &
                If IsNull({Items.Postal}) Then '' Else {Items.Postal}
            )
            """, CrystalSavedFieldType.String, false, true,
            [Reference("Items.Label", 0, 1), Reference("Items.Region", 0, 3), Reference("Items.City", 0, 2),
                Reference("Items.Postal", 0, 4)]);
        using var native = AddressFormulaReport(address, addressFields);
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        foreach (string field in new[] { "Label", "City", "Region", "Postal" }) rows.Columns.Add("Items." + field, typeof(string));
        rows.Rows.Add(1, "Apartment", "Oslo", "me", "0150");
        rows.Rows.Add(2, "", "Oslo", "me", "0150");
        rows.Rows.Add(3, "Apartment", "Oslo", "NO", "0150");
        rows.Rows.Add(4, DBNull.Value, "Zürich", "ZH", "8000");
        rows.Rows.Add(5, DBNull.Value, DBNull.Value, "NO", "0150");
        rows.Rows.Add(6, DBNull.Value, "Oslo", DBNull.Value, "0150");
        rows.Rows.Add(7, DBNull.Value, "Oslo", "NO", DBNull.Value);
        rows.Rows.Add(8, "Apartment", "Oslo", DBNull.Value, "0150");
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        var prepared = definition.Compile(ReportOutputs.Pdf).Prepare(options);

        Assert.Equal(new object?[] { "unit", "unit", "Oslo, NO 0150", "Zürich, ZH 8000", "", "Oslo, ", "Oslo, NO ", null },
            PrintedValues(prepared));

        using var editable = new MemoryStream();
        RdlReport.Save(definition, editable, OfficeConversionLossPolicy.Allow);
        var document = XDocument.Load(editable);
        XNamespace ns = document.Root!.Name.Namespace;
        var formula = Assert.Single(document.Descendants(ns + "TextRun").Select(text => text.Element(ns + "Value")!.Value));
        Assert.Contains("IsNothing(Fields!Items_Label.Value)", formula, StringComparison.Ordinal);
        Assert.Contains("System.String.Concat(captured.ToArray())", formula, StringComparison.Ordinal);
        Assert.Contains("System.String.CompareOrdinal", formula, StringComparison.Ordinal);
    }

    [Fact]
    public void NativeFormulaDeclarationsBindLeadingNotAndConcatenation() {
        byte[] formulas = [
            .. BooleanFormula("HasLabel", "Not IsNull({Items.Label})", Reference("Items.Label", 0, 1)),
            .. Calculated("AddressSuffix", "' ' & 'suite'", CrystalSavedFieldType.String, false, false, []),
            .. Calculated("DeliveryAddress", "{Items.Label} & {@AddressSuffix}", CrystalSavedFieldType.String,
                true, true, [Reference("Items.Label", 0, 1), Reference("@AddressSuffix", 1, 8)]),
            .. Calculated("AddressOrMarker", "If {@HasLabel} Then {@DeliveryAddress} Else 'No suite'", CrystalSavedFieldType.String,
                true, false, [Reference("@HasLabel", 1, 7), Reference("@DeliveryAddress", 1, 9)])
        ];
        using var native = AddressFormulaReport(formulas, displayedFormula: ("@AddressOrMarker", 10));
        var (definition, _) = CrystalReportImport.LoadReport(native, [], useSavedData: false, 360);
        using var rows = new DataTable();
        rows.Columns.Add("Items.Code", typeof(short));
        rows.Columns.Add("Items.Label", typeof(string));
        rows.Rows.Add(1, "East");
        rows.Rows.Add(2, DBNull.Value);
        var options = new ReportRunOptions { Data = new Dictionary<string, DataTable>(StringComparer.Ordinal) { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);

        Assert.Equal(new object?[] { "East suite", "No suite" }, PrintedValues(definition.Compile(ReportOutputs.Pdf).Prepare(options)));
    }

    [Fact]
    public void NativeAddressFormulaRequiresQualifiedOperandsForAmpersand() {
        byte[] address = Calculated("DeliveryAddress", "'Position ' & {?LanguageCode}", CrystalSavedFieldType.String,
            false, false, [Reference("?LanguageCode", 5, 0)]);
        using var native = AddressFormulaReport(address);
        var failure = Assert.Throws<ReportException>(() => CrystalReportImport.LoadReport(native, [], useSavedData: false, 360));
        Assert.Equal("CRYSTAL_DATA_UNSUPPORTED", failure.Code);
        Assert.StartsWith("DeliveryAddress", failure.Location, StringComparison.Ordinal);
        Assert.Contains("matching scalar operands", failure.Message, StringComparison.Ordinal);
    }

    private static MemoryStream AddressFormulaReport(byte[] address, byte[]? extraFields = null,
        (string Name, int Ordinal)? displayedFormula = null) =>
        BlankSectionReport([.. DeclarativeDefinition(extraFields: extraFields, extraFormulas: address),
            .. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false, pageHeight: 6000,
                displayedDetail: (displayedFormula?.Name ?? "@DeliveryAddress", displayedFormula?.Ordinal ?? 7, false, null))]);
}
