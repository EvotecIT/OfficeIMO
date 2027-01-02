using OfficeIMO.Core.Internal;
using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Crystal;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;

namespace OfficeIMO.Reporting.Tests;

public sealed partial class CrystalReportProgramTests {
    [Fact]
    public void TextObjectPrintsItsParagraphsOnSeparateLines() {
        var (definition, fields) = ReadReportHeaderItem(ParagraphObject((1, "Zażółć"), (1, "Second line")));
        using var rows = HeaderRows(fields);
        var options = new ReportData { Tables = { ["Records"] = rows } };
        options.Parameters.Set("LanguageCode", 11d);
        options.Parameters.Set("FromDate", new DateTime(2026, 12, 4));

        var page = Assert.Single(definition.Compile(ReportOutputs.Pdf).Prepare(options).Run().Pages);

        Assert.Contains(page.Items.OfType<PlacedReportText>(), text => text.Value == "Zażółć\nSecond line");
    }

    [Fact]
    public void ParagraphsWithDifferentAlignmentAreNotPrintedAlikeAndAreLocatedInTheDefinition() {
        byte[] text = ParagraphObject((1, "Left"), (3, "Right"));
        Assert.Throws<ReportException>(() => ReadReportHeaderItem(text));

        var same = ReadParagraphs(ParagraphObject((1, "First"), (1, "Second"), (1, "Third")));
        var mixed = ReadParagraphs(text);

        Assert.Equal("First\nSecond\nThird", string.Concat(same.Runs));
        Assert.Equal("Left\nRight", string.Concat(mixed.Runs));
        Assert.Equal(same.Findings + 1, mixed.Findings);
    }

    private static (string?[] Runs, int Findings) ReadParagraphs(byte[] text) {
        byte[] contents = [
            .. Record(0x0086, Record(0x0151)), .. Record(0x009b, [4], Word(0)), .. Record(0x008a, Dword(0), Word(1), StoredEnd("")),
            .. Record(0x0095, Record(0x008c, Dword(600), Word(1), Word(1), StoredEnd("Szczegóły"))), .. text, .. Record(0x0096), .. Record(0x008b),
            .. Record(0x008a, Dword(0), Word(0)), .. Record(0x008b), .. Record(0x0087)
        ];
        using var report = new MemoryStream(OfficeCompoundFileWriter.Write([new OfficeCompoundStream("Contents", DefinitionStream(contents))]));
        var definition = CrystalReport.ReadDefinition(report);
        var item = Assert.Single(definition.Sections.SelectMany(section => section.Objects));
        Assert.Equal("Szczegóły", definition.Sections[0].Name);
        return (item.Runs.Select(run => run.Text).ToArray(), definition.Findings.Count);
    }

    // Saved reports follow a name with an unset reference, an empty marker and a zero option.
    private static byte[] StoredEnd(string name) => [.. Name(name), .. Dword(-1), .. Record(0x0151), 0, 0];

    private static byte[] ParagraphObject(params (byte Alignment, string Text)[] paragraphs) => [
        .. Record(0x00a5, NativeTextGeometry(3000, 240), new byte[8], Word(paragraphs.Length), Dword(0), Word(0)),
        .. NativeTextProperties(visible: true, Reference(string.Empty, 0, 0xffff), left: 1400, top: 20),
        .. paragraphs.SelectMany(paragraph => (byte[])[
            .. Record(0x00c0, new byte[12], [paragraph.Alignment], Word(0), Word(1), [0], Dword(65536)),
            .. Record(0x00c2, Name(paragraph.Text), Dword(0)),
            .. Record(0x0101, Record(0x0100, Dword(0)), UnsetTextReferences(6)),
            .. Record(0x0008, Name("Arial"), new byte[11], Word(400), Dword(80)), .. Record(0x0102), .. Record(0x00c3), .. Record(0x00c1)]),
        .. Record(0x00a6)
    ];
}
