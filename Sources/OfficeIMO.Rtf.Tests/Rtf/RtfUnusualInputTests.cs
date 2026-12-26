using OfficeIMO.Pdf;
using OfficeIMO.Rtf;
using OfficeIMO.Rtf.Markdown;
using OfficeIMO.Rtf.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Rtf;

/// <summary>Valid but unusual RTF, and small files that ask for far more work than they contain.</summary>
public class RtfUnusualInputTests {
    [Fact]
    public void ConsecutiveNotesAttachToTheNearestFreeRunBeforeThem() {
        RtfDocument document = RtfDocument.Load(
            @"{\rtf1\ansi {\b one}{\i two}{\footnote first}{\footnote second}{\b three}{\footnote third}\par}"u8.ToArray());

        var notes = Assert.Single(document.Paragraphs).Inlines.OfType<RtfRun>()
            .Where(run => run.Note != null).ToDictionary(run => run.Text.Trim(), run => run.Note!.ToPlainText().Trim());

        Assert.Equal("second", notes["one"]);
        Assert.Equal("first", notes["two"]);
        Assert.Equal("third", notes["three"]);
    }

    [Fact]
    public void SectionsInheritAndReplaceRunningStoriesInPdf() {
        byte[] pdf = RtfDocument.Load((@"{\rtf1\ansi\sectd{\header FirstHeader}{\footer SharedFooter} One\par" +
            @"\sect\sectd Two\par\sect\sectd{\header ThirdHeader} Three\par}").Select(value => (byte)value).ToArray()).ToPdf().ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(pdf, new PdfLoadOptions { IncludeArtifactText = true });
        string[] pages = read.Pages.Select(page => page.ExtractText()).ToArray();

        Assert.Equal(3, pages.Length);
        Assert.Contains("FirstHeader", pages[0]);
        Assert.Contains("FirstHeader", pages[1]);
        Assert.Contains("ThirdHeader", pages[2]);
        Assert.DoesNotContain("FirstHeader", pages[2]);
        Assert.All(pages, page => Assert.Contains("SharedFooter", page));
    }

    [Fact]
    public void ALongParagraphKeepsItsFontsOnEveryPdfPage() {
        string lines = string.Concat(Enumerable.Repeat(@"{\b Heavy}\line ", 200));
        byte[] pdf = RtfDocument.Load((@"{\rtf1\ansi " + lines + @"\par}").Select(value => (byte)value).ToArray()).ToPdf().ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(pdf);

        Assert.True(read.Pages.Count > 2);
        Assert.All(read.Pages, page => Assert.Contains("Heavy", page.ExtractText()));
    }

    [Fact]
    public void AMergeThatFillsWholeRowsConvertsToPdf() {
        byte[] pdf = RtfDocument.Load((@"{\rtf1\ansi\trowd\clvmgf\cellx3000\intbl Merged\cell\row" +
            @"\trowd\clvmrg\cellx3000\intbl\cell\row\trowd\cellx3000\intbl Last\cell\row\pard\par}").Select(value => (byte)value).ToArray()).ToPdf().ToBytes();

        PdfReadDocument read = PdfReadDocument.Open(pdf);
        string text = Assert.Single(read.Pages).ExtractText();

        Assert.Contains("Merged", text);
        Assert.Contains("Last", text);
    }

    [Fact]
    public void ATableThatIsMostlyMissingCellsIsRejectedBeforeItIsFilled() {
        var document = RtfDocument.Create();
        RtfTable table = document.AddTable(1, 2_000);
        for (int row = 0; row < 2_000; row++) table.AddRow().AddCell();

        Assert.Contains("cells", Assert.Throws<InvalidDataException>(() => document.ToMarkdown()).Message);
        Assert.Contains("cells", Assert.Throws<InvalidDataException>(() => document.ToPdf()).Message);
    }

    [Fact]
    public void RowsThatOnlyContinueAMergeDoNotCountTowardsTheGridOfAPdfTable() {
        string rows = string.Concat(Enumerable.Range(0, 4_100).Select(row => @"\trowd\clvmrg\cellx" + (row % 500 + 1) * 16 + @"\clvmrg\cellx8016\intbl\cell\cell\row"));
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi\trowd\clvmgf\cellx8016\intbl Merged\cell\row" + rows + @"\pard\par}");

        Assert.Contains("Merged", Assert.Single(PdfReadDocument.Open(document.ToPdf().ToBytes()).Pages).ExtractText());
    }

    [Fact]
    public void ATableWithAnotherCellEdgeInEveryRowIsRejectedBeforeItsGridIsFilled() {
        string rows = string.Concat(Enumerable.Range(1, 2_000).Select(row => @"\trowd\cellx" + row * 20 + @"\intbl\cell\row"));
        RtfDocument document = RtfDocument.Parse(@"{\rtf1\ansi" + rows + @"\pard\par}");

        Assert.Contains("cells", Assert.Throws<InvalidDataException>(() => document.ToPdf()).Message);
    }

    [Fact]
    public void AStyleThatChangesKindReplacesAnEarlierStyleWithTheSameId() {
        var document = RtfDocument.Create();
        document.AddStyle(1, "First").Alignment = OfficeAlignment.Center;
        RtfStyle second = document.AddStyle(1, "Second", RtfStyleKind.Character);
        second.Alignment = OfficeAlignment.Right;
        RtfParagraph paragraph = document.AddParagraph("Text");
        paragraph.StyleId = 1;
        Assert.Equal(OfficeAlignment.Center, document.ResolveParagraphFormatting(paragraph).Alignment);

        second.Kind = RtfStyleKind.Paragraph;

        Assert.Equal(OfficeAlignment.Right, document.ResolveParagraphFormatting(paragraph).Alignment);
    }

    [Fact]
    public void AStyleEditedOnACloneChangesOnlyTheClone() {
        var document = RtfDocument.Create();
        document.AddStyle(1, "First").Alignment = OfficeAlignment.Center;
        RtfParagraph paragraph = document.AddParagraph("Text");
        paragraph.StyleId = 1;
        Assert.Equal(OfficeAlignment.Center, document.ResolveParagraphFormatting(paragraph).Alignment);

        RtfDocument clone = document.Clone();
        clone.Styles[0].Alignment = OfficeAlignment.Right;

        Assert.Equal(OfficeAlignment.Right, clone.ResolveParagraphFormatting(clone.Paragraphs[0]).Alignment);
        Assert.Equal(OfficeAlignment.Center, document.ResolveParagraphFormatting(paragraph).Alignment);
    }

    [Fact]
    public void AColorSetOnABaseStyleReachesTheRunsThatInheritIt() {
        var document = RtfDocument.Create();
        document.AddStyle(1, "Unrelated").Color = OfficeColor.FromRgb(1, 2, 3);
        document.AddStyle(2, "Base").Color = OfficeColor.FromRgb(200, 10, 20);
        document.AddStyle(3, "Derived").BasedOnStyleId = 2;
        RtfParagraph paragraph = document.AddParagraph("Colored");
        paragraph.StyleId = 3;

        Assert.Contains("#C80A14", OfficeIMO.Html.HtmlRtfConverterExtensions.ToHtml(document), StringComparison.OrdinalIgnoreCase);
    }
}
