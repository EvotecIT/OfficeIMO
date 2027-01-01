using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using PdfWord = UglyToad.PdfPig.Content.Word;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>Table geometry of saved Word markup that the authoring API does not produce itself.</summary>
public sealed class PdfSourceTableGeometryTests {
    private const string TableNormal = "<w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/>" +
        "<w:tblPr><w:tblInd w:w=\"0\" w:type=\"dxa\"/><w:tblCellMar><w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style>";

    [Theory]
    [InlineData(14, 239.4D)]
    [InlineData(15, 234D)]
    public void AutomaticTableWiderThanTheTextHangsByItsMarginsOnlyBeforeWord2013Layout(int mode, double columnWidth) {
        // 468 pt of text; older layouts let both 5.4 pt outer cell margins into the page margins.
        PdfWord[] words = Convert(Table("<w:tblInd w:w=\"0\" w:type=\"dxa\"/>", new[] { 6000, 6000 },
            Row("", Cell(6000, "FIRST"), Cell(6000, "OTHER"))), TableNormal, mode);
        Assert.InRange(X(words, "OTHER") - X(words, "FIRST"), columnWidth - .1D, columnWidth + .1D);
    }

    [Fact]
    public void OmittedGridCellsKeepTheirAuthoredWidthAndAddNoRowHeight() {
        PdfWord[] words = Convert(Table("", new[] { 20, 2000, 3000 },
            Row("", Cell(2020, "TOP", span: 2), Cell(3000, "TOPNEXT")),
            Row(Skip, Cell(2000, "FIRST"), Cell(3000, "FIRSTNEXT")),
            Row(Skip, Cell(2000, "SECOND"), Cell(3000, "SECONDNEXT"))), TableNormal, 15);
        Assert.InRange(X(words, "FIRST") - X(words, "TOP"), .9D, 1.1D);
        Assert.InRange(X(words, "FIRSTNEXT") - X(words, "FIRST"), 99.9D, 100.1D);
        // Exact 8 pt lines: a placeholder with a line of its own would make the row taller.
        Assert.InRange(Y(words, "FIRST") - Y(words, "SECOND"), 7.9D, 8.1D);
    }

    [Fact]
    public void RowsMayUseMoreColumnsThanTheDeclaredGrid() {
        PdfWord[] words = Convert(Table("", new[] { 1500 },
            Row("", Cell(1500, "ONE"), Cell(1500, "TWO"), Cell(1500, "THREE"))), TableNormal, 15);
        Assert.InRange(X(words, "TWO") - X(words, "ONE"), 74.9D, 75.1D);
        Assert.InRange(X(words, "THREE") - X(words, "TWO"), 74.9D, 75.1D);
        Assert.Equal(Y(words, "ONE"), Y(words, "THREE"), 2);
    }

    [Fact]
    public void StylesWithoutNormalTableUseHalfAPointCellMargins() {
        PdfWord[] words = Convert(Table("", new[] { 2000, 2000 },
            Row("", Cell(2000, "FIRST"), Cell(2000, "NEXT"))), "", 15);
        Assert.InRange(X(words, "FIRST"), 72.4D, 72.6D);
        Assert.InRange(X(words, "NEXT"), 172.4D, 172.6D);
    }

    [Theory]
    [InlineData(0, 25D)]
    [InlineData(100, 34D)]
    public void MinimumRowHeightFitsTheRuleOfTheRowAboveInsideTheTopMargin(int margin, double pitch) {
        const string height = "<w:trPr><w:trHeight w:val=\"480\"/></w:trPr>";
        string margins = "<w:tblCellMar><w:top w:w=\"" + margin + "\" w:type=\"dxa\"/><w:bottom w:w=\"" + margin + "\" w:type=\"dxa\"/></w:tblCellMar>";
        const string bordered = "<w:tcBorders><w:top w:val=\"nil\"/><w:bottom w:val=\"single\" w:sz=\"8\" w:space=\"0\" w:color=\"000000\"/></w:tcBorders>";
        PdfWord[] words = Convert(Table(margins, new[] { 2000 },
            Row(height, Cell(2000, "FIRST", extra: bordered)), Row(height, Cell(2000, "SECOND", extra: bordered)),
            Row(height, Cell(2000, "THIRD", extra: bordered))), TableNormal, 15);
        // 24 pt of authored height, then either the 1 pt rule or 5 pt margins above and below that already hold it.
        Assert.InRange(Y(words, "SECOND") - Y(words, "THIRD"), pitch - .1D, pitch + .1D);
    }

    [Fact]
    public void NestedTableStaysAGridBelowAVerticallyMergedCell() {
        string inner = Table("", new[] { 1500, 1500 }, Row("", Cell(1500, "INNERLEFT"), Cell(1500, "INNERRIGHT")));
        PdfWord[] words = Convert(Table("", new[] { 4000, 4000 },
            Row("", Cell(4000, "MERGED", extra: "<w:vMerge w:val=\"restart\"/>"), Cell(4000, "UPPER")),
            Row("", Cell(4000, "", extra: "<w:vMerge/>"), Cell(4000, "LOWER")),
            Row("", Cell(4000, "", content: inner), Cell(4000, "PEER"))), TableNormal, 15);
        Assert.Equal(Y(words, "INNERLEFT"), Y(words, "INNERRIGHT"), 2);
        Assert.InRange(X(words, "INNERRIGHT") - X(words, "INNERLEFT"), 74.9D, 75.1D);
        Assert.InRange(Y(words, "UPPER") - Y(words, "LOWER"), 7.9D, 8.1D);
    }

    [Fact]
    public void ListLevelIndentReplacesTheParagraphStyleIndentInCellsAndBody() {
        const string styles = TableNormal + "<w:style w:type=\"paragraph\" w:styleId=\"Indented\"><w:name w:val=\"Indented\"/><w:pPr><w:ind w:left=\"2880\"/></w:pPr></w:style>";
        const string properties = "<w:pStyle w:val=\"Indented\"/><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>";
        PdfWord[] words = Convert("<w:p><w:pPr>" + properties + "</w:pPr>" + Run("BODYITEM") + "</w:p>" +
            Table("", new[] { 5000 }, Row("", Cell(5000, "", content: "<w:p><w:pPr>" + properties + "</w:pPr>" + Run("CELLITEM") + "</w:p>"))), styles, 15);
        Assert.InRange(X(words, "BODYITEM"), 107.9D, 108.1D);
        Assert.InRange(X(words, "CELLITEM"), 113.3D, 113.5D);
    }

    // The list numbers the first style that asks for its level. The second has no number, but keeps the indents of the level
    // under its own, whatever level the paragraph asks for.
    [Theory]
    [InlineData("", "", 90D)]
    [InlineData("<w:ind w:left=\"1440\"/>", "", 126D)]
    [InlineData("", "<w:ind w:left=\"1440\"/>", 126D)]
    [InlineData("", "<w:numPr><w:ilvl w:val=\"1\"/></w:numPr>", 90D)]
    [InlineData("", "<w:numPr><w:numId w:val=\"0\"/></w:numPr>", 72D)]
    public void StyleWithoutItsListNumberKeepsTheIndentsOfTheLevel(string styleIndent, string direct, double expected) {
        static string Style(string id, string indent) => $"<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"{id}\"><w:name w:val=\"{id}\"/><w:basedOn w:val=\"Normal\"/>" +
            $"<w:pPr><w:numPr><w:numId w:val=\"1\"/></w:numPr>{indent}</w:pPr></w:style>";
        PdfWord[] words = Convert("<w:p><w:pPr><w:pStyle w:val=\"First\"/></w:pPr>" + Run("NUMBERED") + "</w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Second\"/>" + direct + "</w:pPr>" + Run("PLAIN") + "</w:p>", Style("First", "") + Style("Second", styleIndent), 15);

        Assert.Equal(new[] { "1.", "NUMBERED", "PLAIN" }, words.Select(word => word.Text));
        Assert.Equal(expected, X(words, "PLAIN"), 1);
    }

    private const string Skip = "<w:trPr><w:gridBefore w:val=\"1\"/><w:wBefore w:w=\"20\" w:type=\"dxa\"/></w:trPr>";

    private static string Run(string text) => "<w:r><w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/><w:sz w:val=\"12\"/></w:rPr><w:t>" + text + "</w:t></w:r>";

    private static string Cell(int preferred, string marker, int span = 1, string extra = "", string? content = null) {
        return "<w:tc><w:tcPr><w:tcW w:w=\"" + preferred + "\" w:type=\"dxa\"/>" +
            (span > 1 ? "<w:gridSpan w:val=\"" + span + "\"/>" : "") + extra + "</w:tcPr>" + content +
            "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"160\" w:lineRule=\"exact\"/></w:pPr>" + (marker.Length > 0 ? Run(marker) : "") + "</w:p></w:tc>";
    }

    private static string Row(string properties, params string[] cells) => "<w:tr>" + properties + string.Concat(cells) + "</w:tr>";

    private static string Table(string properties, int[] grid, params string[] rows) =>
        "<w:tbl><w:tblPr><w:tblW w:w=\"0\" w:type=\"auto\"/>" + properties + "</w:tblPr><w:tblGrid>" +
        string.Concat(grid.Select(width => "<w:gridCol w:w=\"" + width + "\"/>")) + "</w:tblGrid>" + string.Concat(rows) + "</w:tbl>";

    private static double X(PdfWord[] words, string text) => Assert.Single(words, word => word.Text == text).Letters[0].StartBaseLine.X;

    private static double Y(PdfWord[] words, string text) => Assert.Single(words, word => word.Text == text).Letters[0].StartBaseLine.Y;

    private static PdfWord[] Convert(string body, string styles, int mode) {
        const string ns = " xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";
        using var stream = new MemoryStream();
        using (WordprocessingDocument package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document)) {
            MainDocumentPart main = package.AddMainDocumentPart();
            main.Document = new W.Document("<w:document" + ns + "><w:body>" + body + "<w:p/><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/>" +
                "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
            main.AddNewPart<StyleDefinitionsPart>().Styles = new W.Styles("<w:styles" + ns + ">" +
                "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style>" + styles + "</w:styles>");
            main.AddNewPart<NumberingDefinitionsPart>().Numbering = new W.Numbering("<w:numbering" + ns + "><w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/>" +
                "<w:numFmt w:val=\"decimal\"/><w:lvlText w:val=\"%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"360\"/></w:pPr></w:lvl></w:abstractNum>" +
                "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
            main.AddNewPart<DocumentSettingsPart>().Settings = new W.Settings("<w:settings" + ns + "><w:compat><w:compatSetting w:name=\"compatibilityMode\" " +
                "w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"" + mode + "\"/></w:compat></w:settings>");
        }
        using WordDocument document = WordDocument.Load(new MemoryStream(stream.ToArray()));
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PdfOptions = { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() }
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        return Assert.Single(pdf.GetPages()).GetWords().ToArray();
    }
}
