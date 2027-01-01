using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfPageFootnoteTests {
    [Fact]
    public void NotesOfAPageWithColumnsFillTheColumnsBelowOneSeparator() {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = Enumerable.Range(1, 2).Select(number => document.Content.DefineFootnote(body => {
            for (int line = 1; line <= 2; line++) body.Paragraph($"Note{number}Line{line}", style: Style());
        }, new PdfFootnoteOptions { Separator = body => body.Paragraph("Separator", style: Style()) })).ToArray();
        document.Content.Columns(column => {
            for (int line = 1; line <= 10; line++) {
                int current = line;
                column.Paragraph(paragraph => paragraph.AddRuns(new[] {
                    current is 2 or 7 ? PdfTextRun.Create("Body" + current).WithFootnoteReference(notes[current / 7]) : PdfTextRun.Create("Body" + current)
                }), style: Style());
            }
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        UglyToad.PdfPig.Content.Word[] words = pdf.GetPage(1).GetWords().ToArray();
        UglyToad.PdfPig.Content.Word separator = Assert.Single(words, word => word.Text == "Separator");
        UglyToad.PdfPig.Content.Word[] noteWords = words.Where(word => word.Text.StartsWith("Note", StringComparison.Ordinal)).ToArray();
        Assert.Equal(4, noteWords.Length);
        Assert.Equal(2, noteWords.Count(word => word.BoundingBox.Left < 130D));
        Assert.All(noteWords, word => Assert.True(word.BoundingBox.Top < separator.BoundingBox.Bottom + 1D));
        Assert.All(words.Where(word => word.Text.StartsWith("Body", StringComparison.Ordinal)),
            word => Assert.True(word.BoundingBox.Bottom > separator.BoundingBox.Top - 1D));
        Assert.Equal(10, pdf.GetPages().SelectMany(page => page.GetWords()).Count(word => word.Text.StartsWith("Body", StringComparison.Ordinal)));
    }

    [Fact]
    public void NoteThatContinuesBelowColumnsWrapsToTheirWidth() {
        PdfDocument document = PdfDocument.Create(Options());
        string text = string.Join(" ", Enumerable.Range(1, 120).Select(index => "w" + index.ToString("000", System.Globalization.CultureInfo.InvariantCulture)));
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph(text, style: Style()));
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());
        document.Content.Columns(column => {
            for (int line = 1; line <= 40; line++) column.Paragraph("Body" + line, style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(text.Split(' '), pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text)
            .Where(word => word.Length == 4 && word[0] == 'w').OrderBy(word => word, StringComparer.Ordinal));
        UglyToad.PdfPig.Content.Word[] continued = pdf.GetPage(2).GetWords().Where(word => word.Text[0] == 'w').ToArray();
        Assert.NotEmpty(continued);
        Assert.DoesNotContain(continued, word => word.BoundingBox.Left < 130D && word.BoundingBox.Right > 130D);
    }

    [Theory]
    [InlineData("repeated")]
    [InlineData("rotated")]
    [InlineData("floating")]
    public void TableReferencesPrintTheirNoteOnceOnTheirFirstPage(string place) {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("TableNote", style: Style()));
        PdfTableStyle style = FootnoteTableStyle();
        if (place == "repeated") style.HeaderRowCount = 1;
        if (place == "floating") style.Position = new PdfTablePosition();
        var reference = new PdfTableCell(new[] { PdfTextRun.Create("Mark").WithFootnoteReference(note) }, paragraphs: null,
            textRotation: place == "rotated" ? 90 : 0);
        var rows = new List<PdfTableCell[]> { new[] { reference, new PdfTableCell("First") } };
        if (place == "repeated")
            for (int row = 1; row <= 14; row++) rows.Add(new[] { new PdfTableCell("Row" + row), new PdfTableCell("Text") });
        document.Content.Table(rows, new PdfTableOptions { Style = style });
        document.Content.Paragraph("After", style: Style());

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(1, pdf.GetPages().Sum(page => page.Text.Split(new[] { "TableNote" }, StringSplitOptions.None).Length - 1));
        Assert.Contains("TableNote", pdf.GetPage(1).Text);
        if (place == "repeated") Assert.Contains("Mark", pdf.GetPage(2).Text);
    }

    [Theory]
    [InlineData("list", 4)]
    [InlineData("list", 12)]
    [InlineData("row", 5)]
    [InlineData("row", 24)]
    [InlineData("panels", 4)]
    [InlineData("kept", 15)]
    [InlineData("line", 16)]
    public void TextThatContinuesAcrossColumnPagesKeepsEachNoteOnceWithItsReference(string shape, int linesBefore) {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = Enumerable.Range(0, 6).Select(number =>
            document.Content.DefineFootnote(body => body.Paragraph($"N{number}n", style: Style()))).ToArray();
        PdfTextRun Reference(int number) => PdfTextRun.Create($"R{number}r").WithFootnoteReference(notes[number]);
        PdfTextRun Words(int count) => PdfTextRun.Create(" " + string.Join(" ", Enumerable.Repeat("word", count)) + " ");
        int expected = shape switch { "list" => 2, "row" => 6, "line" => 3, _ => 4 };
        document.Content.Columns(column => {
            for (int line = 0; line < linesBefore; line++) column.Paragraph("Before", style: Style());
            if (shape == "list") {
                column.List(new[] { new PdfListItem(new[] { Words(24), Reference(0), Words(24), Reference(0), Words(24), Reference(1) }) });
            } else if (shape == "row") {
                PdfTextRun[] runs = Enumerable.Range(0, 6).SelectMany(number => new[] { Words(9), Reference(number) }).ToArray();
                column.Table(new[] { new[] { new PdfTableCell(runs, paragraphs: null) } }, new PdfTableOptions { Style = FootnoteTableStyle() });
            } else if (shape == "line") {
                // Only two of the notes fit below the line, so it moves with all of them.
                column.Paragraph(paragraph => paragraph.AddRuns(new[] { Reference(0), Reference(1), Reference(2) }), style: Style());
            } else {
                column.Panel(outer => {
                    PdfParagraphStyle joined = Style();
                    joined.KeepWithNext = true;
                    outer.Paragraph(paragraph => paragraph.AddRuns(new[] { Words(60), Reference(0) }), style: joined);
                    outer.Panel(inner => {
                        foreach (int number in new[] { 1, 2, 3 })
                            inner.Paragraph(paragraph => paragraph.AddRuns(new[] { Reference(number) }), style: Style());
                    }, new PdfPanelStyle { KeepTogether = shape == "kept" });
                }, new PdfPanelStyle { KeepTogether = false });
            }
            column.Paragraph("After", style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = true, BalanceTableRowLines = true });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        string[] pages = pdf.GetPages().Select(page => page.Text).ToArray();
        for (int number = 0; number < expected; number++) {
            int page = Array.FindIndex(pages, text => text.Contains($"R{number}r"));
            Assert.Equal(new[] { page }, Enumerable.Range(0, pages.Length)
                .SelectMany(index => Enumerable.Repeat(index, pages[index].Split(new[] { $"N{number}n" }, StringSplitOptions.None).Length - 1)));
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NoteInAGroupContinuesInNarrowerColumns(bool nested) {
        PdfDocument document = PdfDocument.Create(Options());
        string[] words = Enumerable.Range(100, 120).Select(index => "w" + index.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        void Text(PdfContentBuilder body) {
            body.Paragraph(string.Join(" ", words.Take(100)), style: Style());
            body.Paragraph(string.Join(" ", words.Skip(100)), style: Style());
        }
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => {
            body.Flow(group => { if (nested) group.Flow(Text); else Text(group); });
            body.Paragraph("LastBlock", style: Style());
        });
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());
        document.Content.Columns(column => {
            for (int line = 1; line <= 40; line++) column.Paragraph("Body" + line, style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = false });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        string[] printed = pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text).ToArray();
        Assert.Equal(words, printed.Where(word => word.Length == 4 && word[0] == 'w').OrderBy(word => word, StringComparer.Ordinal));
        Assert.Single(printed, "LastBlock");
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text[0] == 'w');
    }

    [Fact]
    public void KeptPositionedTableLeavesNotesThatDoNotFitToTheNextPage() {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("TableNote", style: Style()));
        PdfTableStyle style = FootnoteTableStyle();
        style.Position = new PdfTablePosition();
        style.KeepTogether = true;
        var rows = new List<PdfTableCell[]> { new[] { new PdfTableCell(new[] { PdfTextRun.Create("Mark").WithFootnoteReference(note) }, paragraphs: null) } };
        for (int row = 1; row <= 9; row++) rows.Add(new[] { new PdfTableCell("Row" + row) });
        document.Content.Table(rows, new PdfTableOptions { Style = style });
        document.Content.Paragraph("After", style: Style());

        using PdfPigDocument pdf = PdfPigDocument.Open(ToBytesWithLateNotes(document));
        Assert.Contains("Row9", pdf.GetPage(1).Text);
        Assert.DoesNotContain("TableNote", pdf.GetPage(1).Text);
        Assert.Contains("TableNote", pdf.GetPage(2).Text);
    }

    [Fact]
    public void TurnedCellPrintsOnlyTheNotesOfTheLinesItShows() {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = new[] { "ShownNote", "HiddenNote" }
            .Select(text => document.Content.DefineFootnote(body => body.Paragraph(text, style: Style()))).ToArray();
        PdfTableStyle style = FootnoteTableStyle();
        style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(20D) };
        style.FixedRowHeights = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(50D) };
        PdfTableCellParagraph[] paragraphs = new[] { PdfTextRun.Create("First").WithFootnoteReference(notes[0]), PdfTextRun.Create("Next"),
            PdfTextRun.Create("Next"), PdfTextRun.Create("Next"), PdfTextRun.Create("Last").WithFootnoteReference(notes[1]) }
            .Select(run => new PdfTableCellParagraph(new[] { run })).ToArray();
        document.Content.Table(new[] { new[] { new PdfTableCell(paragraphs.SelectMany(paragraph => paragraph.Runs), paragraphs, textRotation: 90) } },
            new PdfTableOptions { Style = style });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        string text = string.Concat(pdf.GetPages().Select(page => page.Text));
        Assert.Contains("ShownNote", text);
        Assert.DoesNotContain("Last", text);
        Assert.DoesNotContain("HiddenNote", text);
    }

    [Theory]
    [InlineData("table", 1, 3, false)]
    [InlineData("table", 1, 3, true)]
    [InlineData("table", 24, 12, true)]
    [InlineData("panel", 1, 3, false)]
    [InlineData("image", 1, 3, false)]
    [InlineData("image", 18, 2, true)]
    public void TitleKeptWithTheNextBlockPrintsInBalancedColumns(string next, int titleWords, int linesBefore, bool noted) {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => body.Paragraph("KeptNote", style: Style()));
        PdfTextRun marked = noted ? PdfTextRun.Create("Marked").WithFootnoteReference(note) : PdfTextRun.Create("Marked");
        PdfParagraphStyle title = Style();
        title.KeepWithNext = true;
        document.Content.Columns(column => {
            for (int line = 0; line < linesBefore; line++) column.Paragraph("Before", style: Style());
            column.Paragraph(string.Join(" ", Enumerable.Repeat("Title", titleWords)), style: title);
            if (next == "table") {
                PdfTableStyle style = FootnoteTableStyle();
                style.RepeatHeaderRowCount = style.HeaderRowCount = 1;
                column.Table(new[] { new[] { new PdfTableCell(new[] { marked }, paragraphs: null) }, new[] { new PdfTableCell("Row") }, new[] { new PdfTableCell("Row") } },
                    new PdfTableOptions { Style = style });
            } else if (next == "panel") {
                column.Panel(panel => {
                    panel.Paragraph(paragraph => paragraph.AddRuns(new[] { marked }), style: Style());
                    for (int line = 0; line < 3; line++) panel.Paragraph("Row", style: Style());
                }, new PdfPanelStyle { KeepTogether = true });
            } else {
                column.Image(PdfPngTestImages.CreateRgbPng(2, 2), global::OfficeIMO.OfficeLength.Points(40D), global::OfficeIMO.OfficeLength.Points(45D),
                    new PdfImageStyle { KeepWithNext = true });
                column.Paragraph(paragraph => paragraph.AddRuns(new[] { marked }), style: Style());
            }
            column.Paragraph("After", style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = true, BalanceTableRowLines = true, BalanceParagraphLines = true });

        bool late = false;
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes(new PdfSaveOptions {
            OnReport = report => late = report.Diagnostics.Any(item => item.Code == "footnote-on-later-page")
        }));
        string[] words = pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text).ToArray();
        Assert.Equal(linesBefore, words.Count(word => word == "Before"));
        Assert.Equal(titleWords, words.Count(word => word == "Title"));
        Assert.Single(words, "After");
        int reference = Array.FindIndex(pdf.GetPages().ToArray(), page => page.Text.Contains("Marked"));
        Assert.True(reference >= 0);
        Assert.Equal(noted ? 1 : 0, words.Count(word => word == "KeptNote"));
        // No page holds the long title, the picture and the note together.
        Assert.Equal(next == "image" && noted, late);
        if (noted) Assert.Contains("KeptNote", pdf.GetPage(reference + (late ? 2 : 1)).Text);
    }

    [Fact]
    public void NoteTableContinuesInANarrowerColumnWithEveryRowOnce() {
        PdfDocument document = PdfDocument.Create(Options());
        string[] words = Enumerable.Range(100, 96).Select(index => "w" + index.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        var rows = Enumerable.Range(0, 8).Select(row => Enumerable.Range(0, 2)
            .Select(cell => new PdfTableCell(string.Join(" ", words.Skip(row * 12 + cell * 6).Take(6)))).ToArray()).ToArray();
        PdfFootnoteDefinition note = document.Content.DefineFootnote(body => {
            body.Table(rows, new PdfTableOptions { Style = FootnoteTableStyle() });
            body.Paragraph("LastBlock", style: Style());
        });
        document.Content.Columns(column => {
            column.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: Style());
            for (int line = 1; line <= 40; line++) column.Paragraph("Body" + line, style: Style());
        }, new PdfMultiColumnOptions {
            ColumnDefinitions = new[] { 130D, 70D }.Select(width => new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(width)))).ToArray(),
            Gap = global::OfficeIMO.OfficeLength.Points(10D), BalanceLastPage = false
        });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        string[] printed = pdf.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text).ToArray();
        Assert.Equal(words, printed.Where(word => word.Length == 4 && word[0] == 'w').OrderBy(word => word, StringComparer.Ordinal));
        Assert.Single(printed, "LastBlock");
        Assert.Equal(40, printed.Count(word => word.StartsWith("Body", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ContinuedRowPrintsTheNotesOfTheLinesItShows(bool clipped) {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = Enumerable.Range(0, 3).Select(number =>
            document.Content.DefineFootnote(body => { for (int line = 0; line < 2; line++) body.Paragraph($"N{number}n", style: Style()); })).ToArray();
        PdfTextRun Reference(int number) => PdfTextRun.Create($"R{number}r").WithFootnoteReference(notes[number]);
        string before = string.Concat(Enumerable.Repeat("line\n", 12));
        PdfTableStyle style = FootnoteTableStyle();
        PdfTableCell[] row = {
            new(new[] { PdfTextRun.Create(before), Reference(0), PdfTextRun.Create("\nx\ny\n"), Reference(2), PdfTextRun.Create("\nz") }, paragraphs: null),
            new(new[] { PdfTextRun.Create(before), Reference(1), PdfTextRun.Create("\nx\ny") }, paragraphs: null)
        };
        PdfTableCell[][] rows = { row };
        if (clipped) {
            row = new[] { new PdfTableCell(new[] { PdfTextRun.Create("Shown\n"), Reference(0) }, paragraphs: null) };
            rows = Enumerable.Repeat(new[] { new PdfTableCell("Row") }, 12).Concat(new[] { row }).ToArray();
            style.FixedRowHeights = Enumerable.Repeat<global::OfficeIMO.OfficeLength?>(null, 12).Concat(new global::OfficeIMO.OfficeLength?[] { global::OfficeIMO.OfficeLength.Points(10D) }).ToList();
            style.PreservePartialFixedRowLines = true;
        }
        document.Content.Columns(column => {
            for (int line = 0; line < (clipped ? 12 : 19); line++) column.Paragraph("Before", style: Style());
            column.Table(rows, new PdfTableOptions { Style = style });
            column.Paragraph("After", style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = true, BalanceTableRowLines = true });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        string[] pages = pdf.GetPages().Select(page => page.Text).ToArray();
        if (clipped) Assert.DoesNotContain(pages, text => text.Contains("N0n"));
        else for (int number = 0; number < 3; number++) {
            int page = Array.FindIndex(pages, text => text.Contains($"R{number}r"));
            Assert.True(page >= 0);
            Assert.Equal(page, Array.FindIndex(pages, text => text.Contains($"N{number}n")));
        }
    }

    [Fact]
    public void LineThatNamesItsNoteTwiceLeavesEarlierLinesOnTheirPage() {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = Enumerable.Range(0, 2).Select(number =>
            document.Content.DefineFootnote(body => { for (int line = 0; line < 2; line++) body.Paragraph($"N{number}n", style: Style()); })).ToArray();
        PdfTextRun Reference(int number) => PdfTextRun.Create($"R{number}r").WithFootnoteReference(notes[number]);
        PdfTextRun Lines(int count) => PdfTextRun.Create(string.Concat(Enumerable.Repeat("line\n", count)));
        document.Content.Columns(column => {
            for (int line = 0; line < 19; line++) column.Paragraph("Before", style: Style());
            column.Table(new[] { new[] { new PdfTableCell(new[] { Lines(12), Reference(0), PdfTextRun.Create("\n"), Lines(5), Reference(1), Reference(1), PdfTextRun.Create("\n"), Lines(2) }, paragraphs: null) } },
                new PdfTableOptions { Style = FootnoteTableStyle() });
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = true, BalanceTableRowLines = true });

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Contains("R0r", pdf.GetPage(2).Text);
        Assert.Contains("N0n", pdf.GetPage(2).Text);
        Assert.Contains("R1r", pdf.GetPage(3).Text);
        Assert.Contains("N1n", pdf.GetPage(3).Text);
    }

    [Fact]
    public void NoteInColumnsThatStartsAPageLaterIsReported() {
        PdfDocument document = PdfDocument.Create(Options());
        PdfFootnoteDefinition[] notes = Enumerable.Range(0, 2).Select(number => document.Content.DefineFootnote(body => {
            for (int line = 0; line < 3; line++) body.Paragraph($"N{number}n", style: Style());
        })).ToArray();
        PdfTextRun[] cell = { PdfTextRun.Create(string.Concat(Enumerable.Repeat("line\n", 12))), PdfTextRun.Create("Mark").WithFootnoteReference(notes[0]), PdfTextRun.Create("\nx\ny") };
        document.Content.Columns(column => {
            for (int line = 0; line < 10; line++) column.Paragraph("Before", style: Style());
            column.Table(new[] { new[] { new PdfTableCell(cell, paragraphs: null) } }, new PdfTableOptions { Style = FootnoteTableStyle() });
            column.Paragraph("After", style: Style());
        }, new PdfMultiColumnOptions { ColumnCount = 2, BalanceLastPage = true });

        using PdfPigDocument pdf = PdfPigDocument.Open(ToBytesWithLateNotes(document));
        int reference = pdf.GetPages().First(page => page.Text.Contains("Mark")).Number;
        Assert.DoesNotContain("N0n", pdf.GetPage(reference).Text);
        Assert.Contains("N0n", pdf.GetPage(reference + 1).Text);
    }

    // No text is lost, so the default loss policy still writes the file.
    private static byte[] ToBytesWithLateNotes(PdfDocument document) {
        bool reported = false;
        byte[] bytes = document.ToBytes(new PdfSaveOptions {
            OnReport = report => reported = report.Diagnostics.Any(item => item.Code == "footnote-on-later-page")
        });
        Assert.True(reported);
        return bytes;
    }
}
