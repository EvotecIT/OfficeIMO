using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    private const string TocEdgeCaseNamespace = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"";

    [Fact]
    public void RefreshListOfFigures_MatchesTheWholeSequenceInstructionSplitOverRuns() {
        using WordDocument document = WordDocument.Create();
        WordTableOfContent list = document.AddTableOfContent();
        document.AddParagraphFromXml(CaptionXml("Figure 1 Network diagram", " SEQ Figure \\* ARABIC "));
        document.AddParagraphFromXml(CaptionXml("Figures 1 Other sequence", " SEQ Figure", "s \\* ARABIC "));

        WordCaptionListRefreshReport report = list.RefreshListOfFigures();

        Assert.True(document.IsSdkDeferred);
        WordCaptionListEntry entry = Assert.Single(report.Entries);
        Assert.Contains("Network diagram", entry.Text);
    }

    [Fact]
    public void TableOfContent_SplittingItsParagraphKeepsOnePageBreakAndOneSectionBreak() {
        byte[] bytes;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Introduction");
            document.AddParagraphFromXml(
                $"<w:p {TocEdgeCaseNamespace}><w:pPr><w:pageBreakBefore/><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:pPr>" +
                "<w:r><w:t>Contents</w:t></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
                "<w:r><w:instrText xml:space=\"preserve\"> TOC \\o \"1-3\" \\h \\z \\u </w:instrText></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>No entries</w:t></w:r>" +
                "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" +
                "<w:r><w:t>After</w:t></w:r></w:p>");
            document.AddParagraph("Body");

            Assert.NotNull(document.TableOfContent);
            Assert.True(document.IsSdkDeferred);
            bytes = document.ToBytes();
        }

        string xml = ReadDocumentPart(bytes);
        Assert.Equal(1, Regex.Matches(xml, "<w:pageBreakBefore").Count);
        Assert.Equal(2, Regex.Matches(xml, "<w:sectPr").Count);
        using WordDocument reopened = WordDocument.Load(new MemoryStream(bytes));
        Assert.Equal(2, reopened.Sections.Count);
    }

    private static string CaptionXml(string text, params string[] instructionParts) {
        string[] words = text.Split(new[] { ' ' }, 3);
        return $"<w:p {TocEdgeCaseNamespace}><w:pPr><w:pStyle w:val=\"Caption\"/></w:pPr>" +
            $"<w:r><w:t xml:space=\"preserve\">{words[0]} </w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"begin\"/></w:r>" +
            string.Concat(instructionParts.Select(part => $"<w:r><w:instrText xml:space=\"preserve\">{part}</w:instrText></w:r>")) +
            $"<w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>{words[1]}</w:t></w:r>" +
            "<w:r><w:fldChar w:fldCharType=\"end\"/></w:r>" +
            $"<w:r><w:t xml:space=\"preserve\"> {words[2]}</w:t></w:r></w:p>";
    }

    private static string ReadDocumentPart(byte[] package) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry("word/document.xml")!.Open());
        return reader.ReadToEnd();
    }
}
