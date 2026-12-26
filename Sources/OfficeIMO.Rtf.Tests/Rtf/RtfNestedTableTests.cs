using OfficeIMO.Html;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Markdown;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Rtf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Rtf;

public class RtfNestedTableTests {
    private const string WordCompatibleNestedRtf = @"{\rtf1\ansi\deff0{\fonttbl{\f0 Calibri;}}
\trowd\trgaph108\cellx5000
\pard\intbl Outer before\par
\pard\intbl\itap2 Inner A\nestcell{\nonesttables\par}Inner B\nestcell{\nonesttables\par}
\pard\intbl\itap2{\*\nesttableprops\trowd\trgaph108\cellx2500\cellx5000\nestrow}{\nonesttables\par}
\pard\intbl\cell\row}";

    [Fact]
    public void Read_Models_Word_Nested_Table_And_Preserves_Source() {
        RtfDocument result = RtfDocument.Parse(WordCompatibleNestedRtf);

        RtfTable outer = Assert.IsType<RtfTable>(Assert.Single(result.Blocks));
        RtfTableCell outerCell = Assert.Single(Assert.Single(outer.Rows).Cells);
        RtfTable nested = Assert.Single(outerCell.Blocks.OfType<RtfTable>());
        RtfTableRow nestedRow = Assert.Single(nested.Rows);

        Assert.Equal("Outer before", outerCell.Paragraphs[0].ToPlainText());
        Assert.Equal(2, nestedRow.Cells.Count);
        Assert.Equal("Inner A", Assert.Single(nestedRow.Cells[0].Paragraphs).ToPlainText());
        Assert.Equal("Inner B", Assert.Single(nestedRow.Cells[1].Paragraphs).ToPlainText());
        Assert.Equal(2500, nestedRow.Cells[0].RightBoundaryTwips);
        Assert.Equal(WordCompatibleNestedRtf, result.ToRtf(new RtfSaveOptions { PreserveSource = true }));
        Assert.DoesNotContain(result.Diagnostics, diagnostic => diagnostic.Code == "RTF101" && diagnostic.Message.Contains("nesttableprops"));
    }

    [Fact]
    public void Semantic_Writer_RoundTrips_Nested_Table_Structure() {
        RtfDocument document = CreateNestedDocument();

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument roundTrip = RtfDocument.Parse(rtf);
        RtfTable outer = Assert.IsType<RtfTable>(Assert.Single(roundTrip.Blocks));
        RtfTable nested = Assert.Single(Assert.Single(Assert.Single(outer.Rows).Cells).Blocks.OfType<RtfTable>());

        Assert.Contains(@"\itap2", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nestcell", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nesttableprops", rtf, StringComparison.Ordinal);
        Assert.Contains(@"\nestrow", rtf, StringComparison.Ordinal);
        Assert.Single(RtfDocument.Parse(roundTrip.ToRtf()).Blocks);
        Assert.Equal(new[] { "Inner A", "Inner B" }, nested.Rows[0].Cells.Select(cell => cell.Paragraphs[0].ToPlainText()));
    }

    [Fact]
    public void Semantic_Writer_RoundTrips_Multiple_Nested_Rows() {
        RtfDocument document = CreateNestedDocument();
        RtfTable nested = Assert.Single(Assert.Single(Assert.Single(Assert.IsType<RtfTable>(document.Blocks[0]).Rows).Cells).Blocks.OfType<RtfTable>());
        RtfTableRow secondRow = nested.AddRow();
        secondRow.AddCell(OfficeLength.Points(120)).AddParagraph("Inner C");
        secondRow.AddCell(OfficeLength.Points(240)).AddParagraph("Inner D");

        RtfDocument roundTrip = RtfDocument.Parse(document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }));
        RtfTable roundTripOuter = Assert.IsType<RtfTable>(Assert.Single(roundTrip.Blocks));
        RtfTable roundTripNested = Assert.Single(Assert.Single(Assert.Single(roundTripOuter.Rows).Cells).Blocks.OfType<RtfTable>());

        Assert.Equal(2, roundTripNested.Rows.Count);
        Assert.Equal(new[] { "Inner A", "Inner B" }, roundTripNested.Rows[0].Cells.Select(cell => cell.Paragraphs[0].ToPlainText()));
        Assert.Equal(new[] { "Inner C", "Inner D" }, roundTripNested.Rows[1].Cells.Select(cell => cell.Paragraphs[0].ToPlainText()));
    }

    [Fact]
    public void Semantic_Writer_RoundTrips_Adjacent_Nested_Tables_As_Distinct_Blocks() {
        RtfDocument document = RtfDocument.Create();
        RtfTable outer = document.AddTable(1, 1);
        RtfTableCell outerCell = outer.Rows[0].Cells[0];
        outerCell.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("First nested table");
        outerCell.AddTable(1, 1).Rows[0].Cells[0].AddParagraph("Second nested table");

        RtfDocument roundTrip = RtfDocument.Parse(document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }));
        RtfTable readOuter = Assert.IsType<RtfTable>(Assert.Single(roundTrip.Blocks));
        RtfTable[] nestedTables = Assert.Single(Assert.Single(readOuter.Rows).Cells).Blocks.OfType<RtfTable>().ToArray();

        Assert.Equal(2, nestedTables.Length);
        Assert.Equal("First nested table", nestedTables[0].Rows[0].Cells[0].Paragraphs[0].ToPlainText());
        Assert.Equal("Second nested table", nestedTables[1].Rows[0].Cells[0].Paragraphs[0].ToPlainText());
    }

    [Fact]
    public void Semantic_Writer_Closes_Cells_That_Hold_Only_A_Nested_Table() {
        RtfDocument document = RtfDocument.Create();
        RtfTable outer = document.AddTable(1, 1);
        RtfTable levelTwo = outer.Rows[0].Cells[0].AddTable(1, 2);
        levelTwo.Rows[0].Cells[0].AddTable(1, 1).Rows[0].Cells[0].AddParagraph("Deep");
        levelTwo.Rows[0].Cells[1].AddParagraph("Beside");
        levelTwo.AddRow().AddCell(OfficeLength.Points(120)).AddParagraph("Next row");

        RtfDocument roundTrip = RtfDocument.Parse(document.ToRtf(new RtfSaveOptions { IncludeGenerator = false }));
        RtfTableCell outerCell = Assert.Single(Assert.Single(Assert.IsType<RtfTable>(Assert.Single(roundTrip.Blocks)).Rows).Cells);
        RtfTable readLevelTwo = Assert.Single(outerCell.Blocks.OfType<RtfTable>());

        Assert.Equal(2, readLevelTwo.Rows.Count);
        RtfTableCell[] firstRow = readLevelTwo.Rows[0].Cells.ToArray();
        Assert.Equal(2, firstRow.Length);
        RtfTable readLevelThree = Assert.Single(firstRow[0].Blocks.OfType<RtfTable>());
        Assert.Equal("Deep", Assert.Single(Assert.Single(Assert.Single(readLevelThree.Rows).Cells).Paragraphs).ToPlainText());
        Assert.Equal("Beside", Assert.Single(firstRow[1].Paragraphs).ToPlainText());
        Assert.Equal("Next row", Assert.Single(Assert.Single(readLevelTwo.Rows[1].Cells).Paragraphs).ToPlainText());
    }

    [Fact]
    public void Semantic_Writer_RoundTrips_Three_Table_Levels() {
        RtfDocument document = RtfDocument.Create();
        RtfTable outer = document.AddTable(1, 1);
        outer.Rows[0].Cells[0].AddParagraph("Level 1");
        RtfTable levelTwo = outer.Rows[0].Cells[0].AddTable(1, 1);
        levelTwo.Rows[0].Cells[0].AddParagraph("Level 2");
        RtfTable levelThree = levelTwo.Rows[0].Cells[0].AddTable(1, 1);
        levelThree.Rows[0].Cells[0].AddParagraph("Level 3");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument roundTrip = RtfDocument.Parse(rtf);
        RtfTable readOuter = Assert.IsType<RtfTable>(Assert.Single(roundTrip.Blocks));
        RtfTable readLevelTwo = Assert.Single(Assert.Single(Assert.Single(readOuter.Rows).Cells).Blocks.OfType<RtfTable>());
        RtfTable readLevelThree = Assert.Single(Assert.Single(Assert.Single(readLevelTwo.Rows).Cells).Blocks.OfType<RtfTable>());

        Assert.Contains(@"\itap3", rtf, StringComparison.Ordinal);
        Assert.Equal("Level 1", Assert.Single(readOuter.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.ToPlainText().Length > 0).ToPlainText());
        Assert.Equal("Level 2", Assert.Single(readLevelTwo.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.ToPlainText().Length > 0).ToPlainText());
        Assert.Equal("Level 3", Assert.Single(readLevelThree.Rows[0].Cells[0].Paragraphs, paragraph => paragraph.ToPlainText().Length > 0).ToPlainText());
    }

    [Fact]
    public void Semantic_Writer_Emits_Nested_Table_Note_Exactly_Once() {
        RtfDocument document = CreateNestedDocument();
        RtfTable outer = Assert.IsType<RtfTable>(document.Blocks[0]);
        RtfTable nested = Assert.Single(Assert.Single(Assert.Single(outer.Rows).Cells).Blocks.OfType<RtfTable>());
        RtfNote note = document.AddNote(RtfNoteKind.Footnote);
        note.AddParagraph("Nested note");
        nested.Rows[0].Cells[0].Paragraphs[0].AddNoteReference(note, "1");

        string rtf = document.ToRtf(new RtfSaveOptions { IncludeGenerator = false });
        RtfDocument roundTrip = RtfDocument.Parse(rtf);

        Assert.Equal(1, CountOccurrences(rtf, @"{\footnote"));
        Assert.Equal("Nested note", Assert.Single(roundTrip.Notes).ToPlainText());
    }

    [Fact]
    public void Html_Writer_Emits_Semantic_Nested_Tables() {
        string html = CreateNestedDocument().ToHtml();

        Assert.Equal(2, CountOccurrences(html, "<table>"));
        Assert.Contains("Outer before", html, StringComparison.Ordinal);
        Assert.Contains("Inner A", html, StringComparison.Ordinal);
        Assert.Contains("Inner B", html, StringComparison.Ordinal);
    }

    [Fact]
    public void Html_Reader_Preserves_Nested_Table_And_Following_Outer_Cell_Content() {
        const string html = "<table><tr><td><p>Outer before</p><table><tr><td>Inner A</td><td>Inner B</td></tr></table><p>Outer after</p></td></tr></table>";

        RtfDocument document = HtmlConversionDocument.Parse(html).ToRtf();

        RtfTable outer = Assert.IsType<RtfTable>(Assert.Single(document.Blocks));
        RtfTableCell outerCell = Assert.Single(Assert.Single(outer.Rows).Cells);
        RtfTable nested = Assert.Single(outerCell.Blocks.OfType<RtfTable>());
        Assert.Equal(new[] { "Inner A", "Inner B" }, nested.Rows[0].Cells.Select(cell => string.Join("\n", cell.Paragraphs.Select(paragraph => paragraph.ToPlainText()))));
        Assert.Equal(new[] { "Outer before", "Outer after" }, outerCell.Paragraphs.Select(paragraph => paragraph.ToPlainText()));
    }

    [Fact]
    public void Word_Bridge_Preserves_Nested_Tables_In_Both_Directions() {
        RtfDocument source = CreateNestedDocument();

        RtfConversionResult<WordDocument> toWord = source.ConvertToWordWithEvidence();
        using WordDocument word = toWord.Value;
        WordTable outerWordTable = Assert.Single(word.Tables);
        WordTableCell outerWordCell = Assert.Single(Assert.Single(outerWordTable.Rows).Cells);
        Assert.True(outerWordCell.HasNestedTables);
        Assert.Equal(2, Assert.Single(outerWordCell.NestedTables).Rows[0].Cells.Count);

        RtfDocument roundTrip = word.ToRtf();
        RtfTable outer = Assert.IsType<RtfTable>(Assert.Single(roundTrip.Blocks));
        RtfTable nested = Assert.Single(Assert.Single(Assert.Single(outer.Rows).Cells).Blocks.OfType<RtfTable>());
        Assert.Equal(new[] { "Inner A", "Inner B" }, nested.Rows[0].Cells.Select(cell => cell.Paragraphs[0].ToPlainText()));
    }

    [Fact]
    public void Markdown_Flattens_Nested_Table_With_Explicit_Loss_Report() {
        var options = new RtfMarkdownExportOptions();

        RtfConversionResult<string> result = CreateNestedDocument().ConvertToMarkdownTextWithEvidence(options);
        string markdown = result.Value;

        Assert.Contains("Outer before", markdown, StringComparison.Ordinal);
        Assert.Contains("Inner A", markdown, StringComparison.Ordinal);
        Assert.Contains("Inner B", markdown, StringComparison.Ordinal);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.Code == "RTFMD016");
        Assert.Contains(result.Report.NativeDiagnostics, diagnostic =>
            diagnostic.Code == "RTFMD016" && diagnostic.Action == RtfConversionAction.Flattened);
        Assert.Throws<RtfConversionLossException>(() => result.ThrowIfLoss());
    }

    [Fact]
    public void Pdf_Draws_Nested_Tables_As_Tables() {
        PdfCore.PdfDocumentConversionResult result = CreateNestedDocument().ConvertToPdfWithEvidence();

        Assert.DoesNotContain(result.Warnings, warning => warning.Code == "NestedTableFlattened");
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(result.ToBytes());
        var words = pdf.GetPage(1).GetWords().ToList();
        // The nested cells stand side by side below the text of the outer cell.
        var outer = words.First(word => word.Text == "Outer");
        var inner = words.Where(word => word.Text == "Inner").OrderBy(word => word.BoundingBox.Left).Take(2).ToArray();
        Assert.Equal(inner[0].BoundingBox.Bottom, inner[1].BoundingBox.Bottom, 1);
        Assert.True(inner[1].BoundingBox.Left > inner[0].BoundingBox.Right);
        Assert.True(inner[0].BoundingBox.Top < outer.BoundingBox.Bottom);
    }

    [Fact]
    public void Conversion_Surfaces_Reject_Table_Nesting_Beyond_Shared_Limit() {
        RtfDocument document = CreateNestedDocument(RtfTableTraversalGuard.MaxDepth + 1);

        AssertTableDepthLimit(() => document.ToRtf());
        AssertTableDepthLimit(() => document.ToHtml());
        AssertTableDepthLimit(() => document.ToMarkdown());
        AssertTableDepthLimit(() => document.ToPdf());
        AssertTableDepthLimit(() => document.ToWord());
    }

    [Fact]
    public void Word_To_Rtf_Rejects_Table_Nesting_Beyond_Shared_Limit() {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1);
        for (int depth = 1; depth < RtfTableTraversalGuard.MaxDepth + 1; depth++) {
            table = table.Rows[0].Cells[0].AddTable(1, 1);
        }

        AssertTableDepthLimit(() => document.ToRtf());
    }

    [Fact]
    public void Shared_Table_Nesting_Limit_Allows_The_Maximum_Depth() {
        RtfDocument document = CreateNestedDocument(RtfTableTraversalGuard.MaxDepth);

        RtfTableTraversalGuard.ValidateDocument(document);
    }

    private static RtfDocument CreateNestedDocument() {
        RtfDocument document = RtfDocument.Create();
        RtfTable outer = document.AddTable(1, 1);
        RtfTableCell outerCell = outer.Rows[0].Cells[0];
        outerCell.AddParagraph("Outer before");
        RtfTable nested = outerCell.AddTable(1, 2);
        nested.Rows[0].Cells[0].AddParagraph("Inner A");
        nested.Rows[0].Cells[1].AddParagraph("Inner B");
        return document;
    }

    private static RtfDocument CreateNestedDocument(int tableDepth) {
        RtfDocument document = RtfDocument.Create();
        RtfTable table = document.AddTable(1, 1);
        for (int depth = 1; depth < tableDepth; depth++) {
            table = table.Rows[0].Cells[0].AddTable(1, 1);
        }

        table.Rows[0].Cells[0].AddParagraph("Deepest table");
        return document;
    }

    private static void AssertTableDepthLimit(Action action) {
        InvalidDataException exception = Assert.Throws<InvalidDataException>(action);
        Assert.Contains(RtfTableTraversalGuard.MaxDepth.ToString(), exception.Message, StringComparison.Ordinal);
    }

    private static int CountOccurrences(string value, string token) {
        int count = 0;
        int index = 0;
        while ((index = value.IndexOf(token, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += token.Length;
        }

        return count;
    }
}
