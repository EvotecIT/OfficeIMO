using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.TestSupport.OpenXml;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Hyperlinks and equations a caller keeps hold of stay editable after range operations on the same story, and the
/// edits reach the saved package.
/// </summary>
public partial class Word {
    private static readonly XNamespace RetainedW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace RetainedM = "http://schemas.openxmlformats.org/officeDocument/2006/math";

    [Fact]
    public void RetainedHyperlinksSharingATargetEditAfterRangeOperations() {
        var target = new Uri("https://example.test/shared");
        using var fixture = WordDocument.Create();
        WordHyperLink first = fixture.AddParagraph("Intro ").AddHyperLink("First", target);
        WordHyperLink second = fixture.AddParagraph("Middle ").AddHyperLink("Second", target);
        second.Id = first.Id;
        fixture.AddParagraph("Linked text");
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordHyperLink[] links = document.Paragraphs.Select(p => p.Hyperlink).Where(link => link != null).Select(link => link!).ToArray();
        Assert.Equal(2, links.Length);
        Assert.Equal(links[0].Id, links[1].Id);

        Assert.Equal(1, document.ReplaceAll(new Regex("Intro"), "Opening"));
        WordRange middle = document.Paragraphs.First(p => p.Text.StartsWith("Middle", StringComparison.Ordinal)).GetRange(0, 6);
        middle.Format(run => run.Bold = true);
        middle.AddBookmark("middle");
        middle.AddComment("Reviewer", "R", "Checked");
        document.Paragraphs.Last(p => p.Text == "Linked text").GetRange(0, 6).AddHyperLink(new Uri("https://example.test/range"));
        links[0].Text = "First edited";
        links[1].Uri = new Uri("https://example.test/second");
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordHyperLink[] saved = reopened.Paragraphs.Select(p => p.Hyperlink).Where(link => link != null).Select(link => link!)
            .GroupBy(link => link.Id).Select(group => group.First()).ToArray();
        Assert.Equal(new[] { "First edited", "Second", "Linked" }, saved.Select(link => link.Text));
        Assert.Equal(target, saved[0].Uri);
        Assert.Equal(new Uri("https://example.test/second"), saved[1].Uri);
        Assert.Equal(new Uri("https://example.test/range"), saved[2].Uri);
        Assert.StartsWith("Opening", reopened.Paragraphs[0].Text, StringComparison.Ordinal);
        Assert.Contains(reopened.Bookmarks, bookmark => bookmark.Name == "middle");
        Assert.Equal("Checked", Assert.Single(reopened.Comments).Text);
    }

    [Fact]
    public void RetainedHeaderHyperlinkEditsAfterReplacingContentThroughRanges() {
        var target = new Uri("https://example.test/header");
        using var fixture = WordDocument.Create();
        WordParagraph header = fixture.Sections[0].PageSetup.Header.AddParagraph("Header TOKEN ");
        header.AddHyperLink("Header link", target);
        fixture.Sections[0].PageSetup.Header.AddParagraph("Second ").AddHyperLink("Second link", target);
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        var loaded = document.Sections[0].PageSetup.Header;
        WordHyperLink[] links = loaded.Paragraphs.Select(p => p.Hyperlink).Where(link => link != null).Select(link => link!).ToArray();
        Assert.Equal(2, links.Length);

        Assert.Equal(1, document.ReplaceAll(new Regex("TOKEN"), (match, content) => content.AddText("filled").Bold = true));
        loaded.Paragraphs[0].GetRange(0, 6).Replace(content => content.AddText("Top"));
        links[0].Text = "Edited link";
        links[1].Remove(includingParagraph: false);
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var reopened = WordDocument.Load(new MemoryStream(document.ToBytes()));
        var saved = reopened.Sections[0].PageSetup.Header;
        WordHyperLink link = Assert.Single(saved.Paragraphs.Select(p => p.Hyperlink).Where(item => item != null).Select(item => item!)
            .GroupBy(item => item.Id).Select(group => group.First()));
        Assert.Equal("Edited link", link.Text);
        Assert.Equal(target, link.Uri);
        Assert.StartsWith("Top filled", string.Concat(saved.Paragraphs.Where(p => p.Hyperlink == null).Take(3).Select(p => p.Text)), StringComparison.Ordinal);
    }

    [Fact]
    public void RetainedEquationsInsideInlineContainersEditAfterRangeOperations() {
        using var fixture = WordDocument.Create();
        WordPartXml.EditBody(fixture, body => body.PrependChild(new Paragraph {
            InnerXml = $"""
                <w:r xmlns:w="{RetainedW}"><w:t xml:space="preserve">Before </w:t></w:r>
                <w:hyperlink xmlns:w="{RetainedW}" w:anchor="target"><m:oMath xmlns:m="{RetainedM}"><m:r><m:t>a</m:t></m:r></m:oMath></w:hyperlink>
                <w:sdt xmlns:w="{RetainedW}"><w:sdtPr><w:tag w:val="math"/></w:sdtPr><w:sdtContent><m:oMath xmlns:m="{RetainedM}"><m:r><m:t>b</m:t></m:r></m:oMath></w:sdtContent></w:sdt>
                <w:r xmlns:w="{RetainedW}"><w:t xml:space="preserve"> after</w:t></w:r>
                """
        }));
        using var document = WordDocument.Load(new MemoryStream(fixture.ToBytes()));
        WordEquation[] equations = document.Paragraphs.Select(p => p.Equation).Where(equation => equation != null)
            .Select(equation => equation!).ToArray();
        Assert.Equal(new[] { "a", "b" }, equations.Select(equation => equation.Text));

        Assert.Equal(1, document.ReplaceAll(new Regex("Before"), "Ahead"));
        WordParagraph paragraph = document.Paragraphs[0];
        _ = paragraph.GetRange().Text;
        paragraph.GetRange(0, 5).Format(run => run.Italic = true);
        equations[0].Text = "c";
        equations[1].Text = "d";
        Assert.Empty(document.OpenXmlSdkFallbacks);

        using var zip = new ZipArchive(new MemoryStream(document.ToBytes()), ZipArchiveMode.Read);
        XDocument saved;
        using (Stream stream = zip.GetEntry("word/document.xml")!.Open()) saved = XDocument.Load(stream);
        XElement[] texts = saved.Descendants(RetainedM + "t").ToArray();
        Assert.Equal(new[] { "c", "d" }, texts.Select(text => text.Value));
        Assert.Equal("target", (string?)texts[0].Ancestors(RetainedW + "hyperlink").Single().Attribute(RetainedW + "anchor"));
        Assert.Single(texts[1].Ancestors(RetainedW + "sdtContent"));
        Assert.StartsWith("Ahead  after", string.Concat(saved.Descendants(RetainedW + "t").Select(text => text.Value)), StringComparison.Ordinal);
    }
}
