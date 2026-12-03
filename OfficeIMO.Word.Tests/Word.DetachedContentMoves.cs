using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>
/// Content attached in another tree than the one it was built in keeps what it refers to and what the destination
/// document knows about it.
/// </summary>
public partial class Word {
    private static readonly XNamespace MovedR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace MovedPackageRels = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace MovedC = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    [Fact]
    public void InsertTableAfterRejectsAnAnchorFromAnotherDocument() {
        using var document = WordDocument.Create();
        using var other = WordDocument.Create();
        WordParagraph foreignAnchor = other.AddParagraph("Other anchor");
        WordTable table = document.CreateTable(1, 1);

        Assert.Throws<InvalidOperationException>(() => document.InsertTableAfter(foreignAnchor, table));

        Assert.Empty(other.Tables);
        Assert.Empty(document.Tables);
        document.InsertTableAfter(document.AddParagraph("Own anchor"), table);
        Assert.Single(document.Tables);
    }

    [Fact]
    public void TableOfContentsFieldInAttachedStandaloneParagraphIsFound() {
        using var document = WordDocument.Create();
        document.AddParagraph("Body");
        Assert.Null(document.TableOfContent);

        var paragraph = new WordParagraph();
        paragraph.AddField(WordFieldType.TOC);
        document.AddParagraph(paragraph);

        Assert.NotNull(document.TableOfContent);
    }
}
