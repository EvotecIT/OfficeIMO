using System.Data;
using System.Globalization;
using System.Xml.Linq;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData((byte)CrystalSavedFieldType.Int16, false, "CShort(0)")]
    [InlineData((byte)CrystalSavedFieldType.Int32, true, "0I")]
    [InlineData((byte)CrystalSavedFieldType.Number, false, "0R")]
    [InlineData((byte)CrystalSavedFieldType.Currency, true, "0D")]
    public void NativeZeroSuppressionExportsTypedValuesAndPreservesTheNullFallback(
        byte nativeType, bool hiddenByDefault, string rdlZero) {
        var type = (CrystalSavedFieldType)nativeType;
        var definition = ReadNativeZeroSuppression(type, hiddenByDefault);
        Type clrType = definition.Datasets.Single().FieldTypes!["Items.Amount"];
        using var rows = new DataTable();
        rows.Columns.Add("Items.Amount", clrType);
        object negative = Convert.ChangeType(-2, clrType, CultureInfo.InvariantCulture);
        object positive = type switch {
            CrystalSavedFieldType.Currency => (object)0.0000000000000000000000000001m,
            CrystalSavedFieldType.Number => 1e-90d,
            _ => Convert.ChangeType(1, clrType, CultureInfo.InvariantCulture)
        };
        rows.Rows.Add(Convert.ChangeType(0, clrType, CultureInfo.InvariantCulture));
        rows.Rows.Add(negative);
        rows.Rows.Add(positive);
        rows.Rows.Add(DBNull.Value);
        var result = definition.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions { Data = { ["Records"] = rows } }).Run();
        var visible = Assert.Single(result.Pages).Items.OfType<PlacedReportText>().ToArray();
        var expected = hiddenByDefault ? new object?[] { negative, positive } : [negative, positive, null];
        Assert.Equal(expected, visible.Select(text => text.ScalarValue));
        Assert.Equal(new[] { 43d, 68d, 93d }.Take(expected.Length), visible.Select(text => text.Rectangle.Top));

        using var rdl = new MemoryStream();
        RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        XNamespace ns = "http://schemas.microsoft.com/sqlserver/reporting/2016/01/reportdefinition";
        XNamespace designer = "http://schemas.microsoft.com/SQLServer/reporting/reportdesigner";
        var report = XDocument.Load(rdl);
        var binding = Assert.Single(report.Descendants(ns + "Field"));
        Assert.Equal(clrType.FullName, binding.Element(designer + "TypeName")?.Value);
        var box = Assert.Single(report.Descendants(ns + "Textbox"));
        string alias = (string)binding.Attribute("Name")!;
        string boundValue = $"CObj(Fields!{alias}.Value)";
        string expectedValue = hiddenByDefault ? $"If({boundValue}, CObj({rdlZero}))" : boundValue;
        Assert.Equal($"=System.Object.Equals({expectedValue}, CObj({rdlZero}))",
            box.Element(ns + "Visibility")?.Element(ns + "Hidden")?.Value);
        var slot = box.Parent!.Parent!;
        Assert.Equal(ns + "Rectangle", slot.Name);
        Assert.Equal("12.5pt", slot.Element(ns + "Height")?.Value);
        Assert.Null(slot.Element(ns + "Visibility"));
        var reservation = Assert.Single(slot.Element(ns + "ReportItems")!.Elements(ns + "Rectangle"));
        Assert.Equal("true", reservation.Element(ns + "Visibility")?.Element(ns + "Hidden")?.Value);
        Assert.Equal("NoOutput", reservation.Element(ns + "DataElementOutput")?.Value);
        Assert.Equal("12.5pt", reservation.Element(ns + "Height")?.Value);
    }

    private static ReportDefinition ReadNativeZeroSuppression(CrystalSavedFieldType type, bool hiddenByDefault) {
        var unset = Reference(string.Empty, 0, 0xffff);
        byte[] SectionFormat() => Record(0x00ff,
            Record(0x00fe, [4], Word(0), Word(0), Word(1), Word(1), new byte[14], Dword(-1),
                new byte[8], Name(string.Empty), new byte[7], Dword(0)), UnsetTextReferences(14));
        byte[] NumberFormat(bool currency) => Record(0x00f9, Record(0x00f8, Word(0),
            [currency ? (byte)3 : (byte)1], Word(currency ? 1 : 0), Word(1), Word(2), [9, currency ? (byte)2 : (byte)0],
            Word(0), [0], Name(","), Name("."), Name(currency ? "$" : string.Empty), new byte[6], Name("<Default Format>")),
            UnsetTextReferences(14));
        byte[] layout = [
            .. Record(0x0066, new byte[3], Dword(360), Dword(360), Dword(360), Dword(360)),
            .. Record(0x018e, Dword(9000), Dword(12000), UnsetTextReferences(4), Word(1)),
            .. Record(0x0086), .. Record(0x009b, [4], Word(0)),
            .. Record(0x008a, Dword(0), Word(1)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x0095, Record(0x008c, Dword(500), Word(0), Word(1))), .. Record(0x009d), .. SectionFormat(),
            .. Record(0x009f, NativeTextGeometry(2200, 250), Reference("Items.Amount", 0, 0), new byte[6], Word(0), [0]),
            .. NativeTextProperties(!hiddenByDefault, Reference("@Object_Visibility", 1, 0), left: 80, top: 0), .. NativeTextFont(),
            .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0)), unset),
            .. (type == CrystalSavedFieldType.Currency ? NumberFormat(true) : Record(0x00f9)),
            .. (type is CrystalSavedFieldType.Number or CrystalSavedFieldType.Int32 ? NumberFormat(false) : Record(0x00f9)),
            .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5), .. Record(0x00fb), .. Record(0x00eb), .. Record(0x00a0),
            .. Record(0x0096), .. Record(0x008b), .. Record(0x008a, Dword(0), Word(0)), .. Record(0x009c), .. SectionFormat(),
            .. Record(0x008b), .. Record(0x0087)
        ];
        byte[] nativeDefinition = [
            .. Record(0x016d, new byte[32]), .. Field("Amount", type),
            .. PrintCondition("Object_Visibility", 22, "CurrentFieldValue = 0", []),
            .. Formula("Record Selection", 1), .. Formula("Group Selection", 2), .. Formula("Saved Data Selection", 23),
            .. Record(0x0160, [0, 1, 2, 0, 0], Word(0), Word(0),
                [0, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0, 0, 0]),
            .. layout
        ];
        var limits = new OfficeLegacyImportLimits();
        var fields = CrystalDatabaseField.ReadPushedFields(nativeDefinition, limits, default);
        var program = CrystalReportProgram.Read(nativeDefinition, fields, 0, limits, default);
        return CrystalLayoutReader.Read(layout, fields, program, null!, 360, limits, default);
    }
}
