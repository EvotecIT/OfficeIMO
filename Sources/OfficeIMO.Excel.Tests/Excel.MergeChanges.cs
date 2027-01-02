using System;
using System.IO;
using System.Linq;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public class ExcelMergeChangesTests {
    private static readonly byte[] OnePixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    [Fact]
    public void MergeChanges_KeepsBothPeoplesWork() {
        byte[] ancestor = Base();
        byte[] local = Edit(ancestor, book => {
            book["Data"].Cell("A2").Value("Mine");
            book["Data"].Cell("B3").Value(33);
            book["Data"].Cell("D1").Value("My column");
            book.AddSheet("My sheet").Cell("A1").Value("Only mine");
        });
        byte[] incoming = Edit(ancestor, book => {
            book["Data"].Cell("A4").Value("Theirs");
            book["Data"].Cell("B3").Bold = true;
            book["Data"].Cell("C2").Value(0.5);
            book["Data"].Cell("C2").NumberFormat = "0.000%";
            book["Data"].Cell("A7").Formula("SUM(B1:B5)*2");
            book["Notes"].Cell("A1").Value("Their note");
            ExcelSheet added = book.AddSheet("Their sheet");
            added.Cell("A1").Value("Only theirs");
            added.Cell("A1").Bold = true;
            added.Cell("B2").Formula("Data!B1");
            added.AddImage(4, 4, OnePixel);
        });

        using ExcelDocument merged = Open(Merge(ancestor, local, incoming));
        Assert.Equal(new[] { "Data", "Notes", "My sheet", "Their sheet" }, merged.Sheets.Select(sheet => sheet.Name));
        ExcelSheet data = merged["Data"];
        Assert.Equal(("Mine", "Theirs", "My column", 33), (data.Cell("A2").GetValue<string>(), data.Cell("A4").GetValue<string>(), data.Cell("D1").GetValue<string>(), data.Cell("B3").GetValue<int>()));
        Assert.True(data.Cell("B3").Bold);
        Assert.False(data.Cell("B2").Bold);
        Assert.Equal((0.5, "0.000%"), (data.Cell("C2").GetValue<double>(), data.Cell("C2").NumberFormat));
        Assert.Equal("Their note", merged["Notes"].Cell("A1").GetValue<string>());
        Assert.Equal("Only theirs", merged["Their sheet"].Cell("A1").GetValue<string>());
        Assert.True(merged["Their sheet"].Cell("A1").Bold);
        Assert.Single(merged["Their sheet"].Images);
        merged.Calculate();
        Assert.Equal(2 * (1 + 2 + 33 + 4 + 5), data.Cell("A7").GetValue<double>());
        Assert.Empty(merged.ValidateDocument());

        Same(local, Merge(ancestor, local, ancestor));
        Same(incoming, Merge(ancestor, ancestor, incoming));
        Same(local, Merge(ancestor, local, local));
    }

    [Fact]
    public void MergeChanges_ListsEveryConflictAndNamesIt() {
        byte[] ancestor = Base();
        byte[] local = Edit(ancestor, book => {
            book["Data"].Cell("A1").Value("Mine");
            book["Data"].Cell("B2").Value(20);
            book["Notes"].Cell("A1").Value("Kept");
        });
        byte[] incoming = Edit(ancestor, book => {
            book["Data"].Cell("A1").Value("Theirs");
            book["Data"].Cell("B2").Value(20);
            book["Data"].Cell("B5").Value(50);
            book.RemoveSheet("Notes");
        });
        OfficeMergeConflict[] conflicts = Conflicts(ancestor, local, incoming);
        Assert.Equal(2, conflicts.Length);
        Assert.Single(conflicts, conflict => (conflict.Location, conflict.Kind, conflict.Ancestor, conflict.Local, conflict.Incoming)
            == ("Data!A1", OfficeMergeConflictKind.BothChanged, "Row 1", "Mine", "Theirs"));
        Assert.Single(conflicts, conflict => (conflict.Location, conflict.Kind) == ("sheet \"Notes\"", OfficeMergeConflictKind.DeletedAndChanged));
    }

    [Fact]
    public void MergeChanges_NeverPutsAValueInAMovedRow() {
        byte[] ancestor = Base();
        byte[] inserted = Edit(ancestor, book => book["Data"].InsertRows(3));
        byte[] below = Edit(ancestor, book => book["Data"].Cell("B4").Value(44));
        byte[] above = Edit(ancestor, book => book["Data"].Cell("B1").Value(11));
        byte[] reference = Edit(ancestor, book => book["Notes"].Cell("C1").Formula("Data!B4"));

        Assert.Equal(("Data!B4", OfficeMergeConflictKind.Unsupported), Conflicts(ancestor, below, inserted).Select(conflict => (conflict.Location, conflict.Kind)).First());
        Assert.Equal(("Data!B4", OfficeMergeConflictKind.Unsupported), Conflicts(ancestor, inserted, below).Select(conflict => (conflict.Location, conflict.Kind)).First());
        Assert.Equal("Notes!C1", Conflicts(ancestor, reference, inserted).First().Location);

        // Formats and rules belong to cells just as values do.
        Assert.NotEmpty(Conflicts(ancestor, Edit(ancestor, book => book["Data"].Cell("B4").Bold = true), inserted));
        Assert.NotEmpty(Conflicts(ancestor, inserted, Edit(ancestor, book => book["Data"].Range("A4:B4").Merge())));

        using ExcelDocument merged = Open(Merge(ancestor, above, inserted));
        Assert.Equal((11, "Row 3"), (merged["Data"].Cell("B1").GetValue<int>(), merged["Data"].Cell("A4").GetValue<string>()));
    }

    [Fact]
    public void MergeChanges_RefusesFormulasThatLoseTheirSheet() {
        byte[] ancestor = Base();
        byte[] renamed = Edit(ancestor, book => book["Notes"].Name = "Remarks");
        byte[] formula = Edit(ancestor, book => book["Data"].Cell("D1").Formula("Notes!A1"));
        Assert.Equal("Data!D1", Assert.Single(Conflicts(ancestor, renamed, formula)).Location);
        Assert.Equal("Data!D1", Assert.Single(Conflicts(ancestor, formula, renamed)).Location);
        byte[] link = Edit(ancestor, book => book["Data"].AddHyperlink("D2", book["Notes"], "A1"));
        Assert.Single(Conflicts(ancestor, renamed, link));
    }

    [Fact]
    public void MergeChanges_FillsARowTheOtherVersionStoredEmpty() {
        byte[] ancestor = RewriteSheet(Base(), xml => xml.Replace("</sheetData>", "<row r=\"7\" spans=\"1:2\"><c r=\"A7\"/></row></sheetData>"));
        byte[] local = RewriteSheet(ancestor, xml => System.Text.RegularExpressions.Regex.Replace(xml, "(<c r=\"B1\"[^>]*><v>)1<", "${1}11<"));
        byte[] incoming = Edit(ancestor, book => book["Data"].Cell("A7").Value("Theirs"));
        byte[] bytes = Merge(ancestor, local, incoming);
        using ExcelDocument merged = Open(bytes);
        Assert.Equal((11, "Theirs"), (merged["Data"].Cell("B1").GetValue<int>(), merged["Data"].Cell("A7").GetValue<string>()));
        Assert.Empty(merged.ValidateDocument());
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(SheetXml(bytes), "<row r=\"7\"").Cast<object>());
    }

    [Fact]
    public void MergeChanges_TakesARemovedRuleOutOfSeveralOnOneRange() {
        byte[] ancestor = Edit(Base(), book => {
            book["Data"].Range("B1:B5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "1");
            book["Data"].Range("B1:B5").ConditionalFormat().CellIs(ExcelConditionalFormattingOperator.GreaterThan, "3");
        });
        static string Rule(string formula) => "<conditionalFormatting(?:(?!</conditionalFormatting>).)*<formula>" + formula + "</formula>.*?</conditionalFormatting>";
        byte[] incoming = RewriteSheet(ancestor, xml => System.Text.RegularExpressions.Regex.Replace(xml, Rule("1"), string.Empty));
        byte[] local = Edit(ancestor, book => book["Data"].Cell("A1").Value("Mine"));
        foreach (byte[] merged in new[] { Merge(ancestor, local, incoming), Merge(ancestor, incoming, local) }) {
            string xml = SheetXml(merged);
            Assert.DoesNotContain("<formula>1</formula>", xml);
            Assert.Contains("<formula>3</formula>", xml);
        }
    }

    private static string SheetXml(byte[] workbook) {
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(workbook));
        using var reader = new StreamReader(package.GetEntry("xl/worksheets/sheet1.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static byte[] RewriteSheet(byte[] workbook, Func<string, string> rewrite) {
        string xml = SheetXml(workbook), changed = rewrite(xml);
        Assert.NotEqual(xml, changed);
        using var stream = new MemoryStream();
        stream.Write(workbook, 0, workbook.Length);
        using (var package = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            package.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
            using var writer = new StreamWriter(package.CreateEntry("xl/worksheets/sheet1.xml").Open());
            writer.Write(changed);
        }
        return stream.ToArray();
    }

    private static byte[] Base() => Edit(null, book => {
        ExcelSheet data = book.AddSheet("Data");
        for (int row = 1; row <= 5; row++) {
            data.Cell(row, 1).Value("Row " + row);
            data.Cell(row, 2).Value(row);
        }
        book.AddSheet("Notes").Cell("A1").Value("Note");
    });

    private static ExcelDocument Open(byte[] workbook) => ExcelDocument.Load(new MemoryStream(workbook));

    private static byte[] Edit(byte[]? source, Action<ExcelDocument> edit) {
        using ExcelDocument book = source == null ? ExcelDocument.Create(new MemoryStream()) : Open(source);
        edit(book);
        return book.ToBytes();
    }

    private static OfficeMergeConflict[] Conflicts(byte[] ancestor, byte[] local, byte[] incoming) =>
        Assert.Throws<OfficeMergeConflictException>(() => Merge(ancestor, local, incoming)).Conflicts.ToArray();

    private static byte[] Merge(byte[] ancestor, byte[] local, byte[] incoming) {
        using ExcelDocument start = ExcelDocument.Load(new MemoryStream(ancestor), new ExcelLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly }), mine = Open(local), theirs = Open(incoming);
        using ExcelDocument merged = mine.MergeChanges(start, theirs);
        return merged.ToBytes();
    }

    private static void Same(byte[] expected, byte[] actual) {
        using ExcelDocument left = Open(expected), right = Open(actual);
        Assert.Empty(left.CompareWorkbook(right).Differences);
    }
}
