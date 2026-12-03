using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void AddParagraphFromXml_TableOfContentsFieldIsFoundAfterTheBodyWasScanned() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Introduction");
        Assert.Null(document.TableOfContent);

        document.AddParagraphFromXml(
            "<w:p xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
            "<w:fldSimple w:instr=\" TOC \\o &quot;1-3&quot; \\h \\z \\u \"><w:r><w:t>No table of contents entries found.</w:t></w:r></w:fldSimple>" +
            "</w:p>");

        Assert.True(document.IsSdkDeferred);
        Assert.NotNull(document.TableOfContent);
    }
}
