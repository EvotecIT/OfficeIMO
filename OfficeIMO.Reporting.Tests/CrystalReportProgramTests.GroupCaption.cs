using System.Data;
using System.Xml.Linq;
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EmbeddedGroupCaptionUsesTheActiveGroupInPdfAndEditableRdl(bool inHeader) {
        var definition = ReadGroupCaption(inHeader);
        using var rows = new DataTable();
        rows.Columns.Add(GroupField, typeof(string));
        rows.Rows.Add("Zulu");
        rows.Rows.Add("Alpha");
        rows.Rows.Add("Alpha");
        var output = definition.Compile(ReportOutputs.Pdf | ReportOutputs.TabularXlsx)
            .Prepare(new ReportRunOptions { Data = { ["Records"] = rows } }).Run();
        var captions = Assert.Single(output.Pages).Items.OfType<PlacedReportText>().ToArray();
        Assert.Equal(new[] { "Totals for Alpha:\t", "Totals for Zulu:\t" }, captions.Select(caption => caption.Value));
        Assert.All(captions, caption => {
            Assert.Equal(ReportTextAlignment.Right, caption.Alignment);
            Assert.Equal(16.4d, caption.Rectangle.Height);
            Assert.Equal(14d, caption.FontSize);
            Assert.True(caption.Bold);
            Assert.Equal(0x000080, caption.Appearance.TextRgb);
            Assert.True(caption.UsesInlineTabs);
        });
        Assert.Equal(3, Assert.Single(output.Tables).Rows.Count);

        using var pdf = new MemoryStream();
        output.SaveAsPdf(pdf);
        using var rendered = PdfDocument.Load(pdf.ToArray());
        var text = rendered.ExtractText();
        Assert.Contains("Totals for Alpha:", text);
        Assert.Contains("Totals for Zulu:", text);

        using var rdl = new MemoryStream();
        var conversion = RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow);
        Assert.Contains(conversion.Diagnostics, item => item.Code == "RDL_EXPORT_CRYSTAL_INLINE_TABS"
            && item.LossKind == OfficeConversionLossKind.Omission);
        var root = XDocument.Load(rdl).Root!;
        XNamespace ns = root.Name.Namespace;
        var group = Assert.Single(root.Descendants(ns + "Group"), group => group.Element(ns + "GroupExpressions") is not null);
        var box = Assert.Single(root.Descendants(ns + "Textbox"));
        Assert.Equal("Right", Assert.Single(box.Descendants(ns + "TextAlign")).Value);
        Assert.Equal(new[] { "Totals for ", $"=First(Fields!Accounts_Region.Value, \"{group.Attribute("Name")?.Value}\")", ":\t" },
            box.Descendants(ns + "Value").Select(value => value.Value));
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(1, false)]
    public void EmbeddedGroupCaptionRequiresTheQualifiedGroupSlotAndBand(int ordinal, bool inDetail) {
        var definition = ReadGroupCaption(inHeader: true, ordinal, inDetail);
        _ = definition.Compile(ReportOutputs.TabularXlsx);
        var failure = Assert.Throws<ReportException>(() => definition.Compile(ReportOutputs.Pdf));
        Assert.Equal("CRYSTAL_PRINT_UNSUPPORTED", failure.Code);
        Assert.Contains("Embedded text field or layout", failure.Message);
    }

    private static ReportDefinition ReadGroupCaption(bool inHeader, int ordinal = 0, bool inDetail = false) {
        byte[] font = [
            .. Record(0x0101, Record(0x0100, Dword(0x00800000)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(700), Dword(280)), .. Record(0x0102)
        ];
        byte[] Literal(string text) => [.. Record(0x00c2, Name(text), Dword(0)), .. font, .. Record(0x00c3)];
        byte[] caption = [
            .. Record(0x00a5, NativeTextGeometry(4564, 328), new byte[8], Word(1), Dword(0), Word(0)),
            .. NativeTextProperties(true, Reference(string.Empty, 0, 0xffff), left: 0, top: 0),
            .. Record(0x00c0, new byte[12], [3], Word(0), Word(3), [0], Dword(65536), [0]),
            .. Literal("Totals for "),
            .. Record(0x00c4, Reference("Group #1 Name", 4, ordinal), new byte[10], Word(ordinal), [4]),
            .. font, .. Record(0x00ea), .. Record(0x00f1, Record(0x00f0, Word(0), Word(1)), UnsetTextReferences(1)),
            .. Record(0x00f9), .. Record(0x00f9), .. Record(0x00ef), .. Record(0x00f3), .. Record(0x00f7), .. Record(0x00f5),
            .. Record(0x00fb, Record(0x00fa, [1], new byte[16], Dword(65536), Dword(0), [0]), UnsetTextReferences(7)),
            .. Record(0x00eb), .. Record(0x00c5), .. Literal(":\t"), .. Record(0x00c1), .. Record(0x00a6)
        ];
        byte[] groupLayout = [
            .. Record(0x0088, [0, 0, 0, 0, 0, 0, 0, 0, 57, 81, 7, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 255, 255]),
            .. Record(0x009b, [3], Word(0)), .. Area(true, inHeader && !inDetail ? caption : null),
            .. Area(false, !inHeader && !inDetail ? caption : null), .. Group(1), .. Record(0x00e6), .. Record(0x0089)
        ];
        byte[] contents = [.. RecordScopedPageLayout(includePageHeader: false, includeReportFooter: false,
                detailObject: inDetail ? caption : [], pageHeight: 4500),
            .. Definition([], groupLayout: groupLayout)];
        using var native = new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents))]));
        return CrystalReportImport.LoadReport(native, [], useSavedData: false, 360).Definition;

        static byte[] Area(bool header, byte[]? content) {
            ushort tag = header ? (ushort)0x0097 : (ushort)0x0099;
            byte[] band = content is null ? [] : [
                .. Record(tag, Record(0x008c, Dword(400), Word(0), Word(1))), .. Record(0x009d),
                .. Format(header, true), .. content, .. Record((ushort)(tag + 1))
            ];
            return [.. Record(0x008a, Dword(0), Word(content is null ? 0 : 1)), .. Record(0x009c),
                .. Format(header, false), .. band, .. Record(0x008b)];
        }

        static byte[] Format(bool header, bool section) => Record(0x00ff,
            Record(0x00fe, [3], Word(header ? 1 : 0), Word(section ? 1 : 0), Word(1), Word(1), new byte[4],
                Word(section ? 1 : 0), new byte[8], Dword(-1),
                [0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, .. new byte[14]]), UnsetTextReferences(14));
    }
}
