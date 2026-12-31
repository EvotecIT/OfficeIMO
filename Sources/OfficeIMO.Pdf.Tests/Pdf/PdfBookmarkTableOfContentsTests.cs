using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfBookmarkTableOfContentsTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TableOfContents_UnequalColumnContinuationUsesEachActualRightEdge(bool moveBeforeFirstEntry) {
        var entries = Enumerable.Range(0, 6)
            .Select(index => new PdfTableOfContentsEntry("Item " + (char)('A' + index), "details")).ToArray();
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(460), global::OfficeIMO.OfficeLength.Points(200)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(20), Right = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Bottom = global::OfficeIMO.OfficeLength.Points(20) }
            }
        }).Columns(column => {
            column.Spacer(global::OfficeIMO.OfficeLength.Points(moveBeforeFirstEntry ? 145 : 60));
            column.TableOfContents(new PdfTableOfContentsOptions { Entries = entries });
        }, new PdfMultiColumnOptions {
            BalanceLastPage = false,
            ColumnDefinitions = new[] {
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(100)), global::OfficeIMO.OfficeLength.Points(20)),
                new PdfFlowColumn(PdfColumnWidth.Fixed(global::OfficeIMO.OfficeLength.Points(300)), global::OfficeIMO.OfficeLength.Points(0))
            }
        }).PageBreak().Bookmark("details").H1("Destination body").ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        double[] rightEdges = pdf.GetPage(1).Letters.Where(letter => letter.Value == "2")
            .Select(letter => letter.EndBaseLine.X).ToArray();
        Assert.Equal(entries.Length, rightEdges.Length);
        Assert.Contains(rightEdges, edge => Math.Abs(edge - 439D) < 0.05D);
        Assert.All(rightEdges, edge => Assert.InRange(Math.Min(Math.Abs(edge - 119D), Math.Abs(edge - 439D)), 0D, 0.05D));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TableOfContents_SequentialColumnsKeepFinalPageLinksAndBalancedEntries(bool balance) {
        var entries = Enumerable.Range(0, 16)
            .Select(index => new PdfTableOfContentsEntry("Column entry " + index, "details")).ToArray();
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(612), global::OfficeIMO.OfficeLength.Points(400)),
            Margins = { Top = global::OfficeIMO.OfficeLength.Points(30), Bottom = global::OfficeIMO.OfficeLength.Points(30) }
        } })
            .Columns(column => column.TableOfContents(new PdfTableOfContentsOptions {
                Entries = entries, PageNumberFormatter = page => "page-" + page
            }), new PdfMultiColumnOptions { BalanceLastPage = balance })
            .PageBreak().Bookmark("details").H1("Destination body").ToBytes();
        var loaded = PdfDocument.Load(bytes);
        var pages = loaded.Reader.TextByPage();
        int destinationPage = Enumerable.Range(0, pages.Count).Single(index => pages[index].Contains("Destination body")) + 1;
        foreach (var entry in entries) { Assert.Contains(entry.Title, pages[0]); }
        Assert.Contains("page-" + destinationPage, pages[0]);
        Assert.NotEmpty(loaded.Read().GetLinksByDestinationName("details"));
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        if (balance) {
            Assert.Contains(pdf.GetPage(1).Letters, letter => letter.StartBaseLine.X > 300);
        }
    }

    [Theory]
    [InlineData("", 1)]
    [InlineData("Text between the links", 2)]
    public void LinksAreJoinedAcrossATabOnlyWithoutTextBetween(string between, int expected) {
        byte[] bytes = PdfDocument.Create().Bookmark("details").Paragraph(paragraph => {
            paragraph.AddRuns(new[] { PdfTextRun.LinkToBookmark("1", "details", contents: "Entry") });
            if (between.Length > 0) paragraph.AddRuns(new[] { PdfTextRun.Create(between) });
            paragraph.AddRuns(new[] { PdfTextRun.Tab(), PdfTextRun.LinkToBookmark("Title", "details", contents: "Entry") });
        }).ToBytes();

        Assert.Equal(expected, PdfInspector.Inspect(bytes).LinkAnnotations.Count);
    }

    [Fact]
    public void TableOfContents_RowColumnsRetainTheirPageDependentContentRestriction() {
        Assert.Throws<NotSupportedException>(() => PdfDocument.Create()
            .Row(row => row.Column(PdfColumnWidth.Relative(), column => column.TableOfContents())));
    }

    [Fact]
    public void TableOfContents_AuthoredBookmarks_UsesFinalPagesAndSnapshotsEntries() {
        var entries = new[] {
            new PdfTableOfContentsEntry("Details entry", "details", 2),
            new PdfTableOfContentsEntry("Introduction entry", "intro"),
            new PdfTableOfContentsEntry("Excluded entry", "excluded", 3)
        };
        PdfDocument document = PdfDocument.Create()
            .TableOfContents(new PdfTableOfContentsOptions {
                Entries = entries, MaxLevel = 2, PageNumberFormatter = page => "page-" + page
            });
        entries[0] = new PdfTableOfContentsEntry("Changed after composition", "changed");
        document.PageBreak().Bookmark("intro").H1("Introduction body");
        for (int index = 0; index < 100; index++) document.Paragraph(paragraph => paragraph.AddText("Content overflowing the initial page: " + index));
        document.PageBreak().Bookmark("details").H1("Details body");
        byte[] bytes = document.ToBytes();
        var pages = PdfDocument.Load(bytes).Reader.TextByPage();
        int detailPage = Enumerable.Range(0, pages.Count).Single(index => pages[index].Contains("Details body")) + 1;
        Assert.True(detailPage > 3);
        Assert.Contains("Details entry", pages[0]);
        Assert.Contains("page-" + detailPage, pages[0]);
        Assert.Contains("page-2", pages[0]);
        Assert.DoesNotContain("Excluded entry", pages[0]);
        Assert.DoesNotContain("Changed after composition", pages[0]);
        Assert.True(pages[0].IndexOf("Details entry", StringComparison.Ordinal) < pages[0].IndexOf("Introduction entry", StringComparison.Ordinal));
        Assert.NotEmpty(PdfDocument.Load(bytes).Read().GetLinksByDestinationName("details"));
    }
}
