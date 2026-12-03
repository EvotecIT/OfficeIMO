using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2010.Word;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using OfficeIMO.Word.Markdown;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// Markdown conversion reads the document model: elements the package holds untyped don't count, XML comments count
/// as children where the model counts them, and typed elements keep the role their type gives them.
/// </summary>
public sealed class WordMarkdownModelMarkupTests {
    private const string WordNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    private const string MathMarkup =
        "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";

    [Fact]
    public void ABookmarkInsideAMarkupCompatibilityBranchTakesTheImport() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        WordParagraph placeholder = document.AddParagraph("PLACEHOLDER");
        placeholder.AddBookmark("Content");
        WordPartXml.EditBody(document, body => {
            W.Paragraph paragraph = body.Elements<W.Paragraph>().Single(item => item.InnerText == "PLACEHOLDER");
            var choice = new AlternateContentChoice { Requires = "w14" };
            paragraph.InsertBeforeSelf(new AlternateContent(choice));
            paragraph.Remove();
            choice.AppendChild(paragraph);
        });

        Import(document, "Inserted text", new MarkdownWordExportOptions { BookmarkName = "Content" });

        AlternateContentChoice choice = WordPartXml.Body(document).Descendants<AlternateContentChoice>().Single();
        Assert.Contains(choice.Elements<W.Paragraph>(), item => item.InnerText == "Inserted text");
    }

    [Fact]
    public void ImportWritesToAMainDocumentRootTheCallerReplaced() {
        using var document = WordDocument.Create();
        document.AddParagraph("Old");
        MainDocumentPart main = document._wordprocessingDocument!.MainDocumentPart!;
        main.Document = new W.Document(new W.Body(new W.Paragraph(new W.Run(new W.Text("Live")))));

        Import(document, "Inserted text", new MarkdownWordExportOptions());

        Assert.Contains(main.Document.Body!.Elements<W.Paragraph>(), item => item.InnerText == "Inserted text");
    }

    [Fact]
    public void AnInlineContentControlWithTheSameTagIsNotTheImportTarget() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        W.Body body = document._wordprocessingDocument!.MainDocumentPart!.Document!.Body!;
        body.InsertBefore(new W.SdtBlock(
            new W.SdtProperties(new W.Tag { Val = "Target" }),
            new W.SdtContentBlock(new W.Paragraph(new W.Run(new W.Text("Placeholder"))))), body.GetFirstChild<W.SectionProperties>());
        var inline = new W.SdtRun(
            new W.SdtProperties(new W.Tag { Val = "Target" }),
            new W.SdtContentRun(new W.Run(new W.Text("Inline"))));
        body.PrependChild(inline);

        Import(document, "Inserted text", new MarkdownWordExportOptions { ContentControlTag = "Target" });

        List<OpenXmlElement> children = body.ChildElements.ToList();
        int inserted = children.FindIndex(item => item is W.Paragraph && item.InnerText == "Inserted text");
        Assert.Same(body, inline.Parent);
        Assert.True(inserted > children.IndexOf(inline));
    }

    [Fact]
    public void AnXmlCommentBeforeTheImportKeepsTheTableOfContentsInPlaceWhenRegenerated() {
        using var document = WordDocument.Create();
        document.AddParagraph("Before");
        document.AddParagraph("PLACEHOLDER").AddBookmark("Content");
        document.AddParagraph("After");
        WordPartXml.EditBody(document, body => body.PrependChild(new OpenXmlMiscNode(XmlNodeType.Comment, "<!-- note -->")));
        Assert.Contains("<!-- note -->", WordPackageXml.Text(WordPackageXml.Main(document)));

        Import(document, "[TOC]\n\n# Heading", new MarkdownWordExportOptions { BookmarkName = "Content" });
        int expected = TableOfContentIndex(document);
        document.RegenerateTableOfContent();

        Assert.True(expected >= 0);
        Assert.Equal(expected, TableOfContentIndex(document));

        static int TableOfContentIndex(WordDocument document) {
            string control = document.TableOfContent!.Xml().InnerXml;
            return WordPartXml.Body(document).ChildElements.ToList().FindIndex(item => item is W.SdtBlock && item.InnerXml == control);
        }
    }

    [Theory]
    [InlineData("conflictIns")]
    [InlineData("conflictDel")]
    public void ADateControlInsideAConflictMarkBesideAnEquationExports(string conflictName) {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Before ");
        paragraph.AddEquation(MathMarkup);
        paragraph.AddStructuredDocumentTag("Control text");
        paragraph.Edit(paragraphXml => {
            W.SdtRun control = paragraphXml.Elements<W.SdtRun>().Single();
            // A date control: the equation walker hands content controls of this kind back as their own segment.
            control.SdtProperties!.AppendChild(new W.SdtContentDate());
            control.Remove();
            OpenXmlCompositeElement conflict = conflictName == "conflictIns" ? new RunConflictInsertion() : new RunConflictDeletion();
            conflict.AppendChild(control);
            paragraphXml.AppendChild(conflict);
        });

        string markdown = document.ToMarkdown().ToMarkdown();

        Assert.Contains("Control text", markdown, StringComparison.Ordinal);
    }

    [Fact]
    public void AnUntypedHeadingStyleDoesNotRenameTheBookmarkLink() {
        using var document = WordDocument.Create();
        WordParagraph heading = document.AddParagraph("Quick start");
        heading.AddBookmark("quick_start");
        document.AddParagraph("See ").AddHyperLink("Go", "quick_start");
        string expected = document.ToMarkdown().ToMarkdown();

        heading._paragraph.PrependChild(UntypedElement(
            $"<w:pPr xmlns:w=\"{WordNamespace}\"><w:pStyle w:val=\"Heading1\"/></w:pPr>"));
        string actual = document.ToMarkdown().ToMarkdown();

        Assert.Contains("quick_start", expected, StringComparison.Ordinal);
        Assert.Equal(expected, actual);
    }

    [Fact]
    public void UntypedCellBordersRaiseNoBorderWarning() {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
        Assert.DoesNotContain(Warnings(document), warning => warning.Contains("borders", StringComparison.Ordinal));

        CellProperties(table).AppendChild(UntypedElement(
            $"<w:tcBorders xmlns:w=\"{WordNamespace}\"><w:top w:val=\"single\"/></w:tcBorders>"));

        Assert.DoesNotContain(Warnings(document), warning => warning.Contains("borders", StringComparison.Ordinal));
    }

    [Fact]
    public void CellBordersHoldingOnlyAnXmlCommentRaiseTheBorderWarning() {
        using var document = WordDocument.Create();
        WordTable table = document.AddTable(1, 1, WordTableStyle.TableNormal);
        Assert.DoesNotContain(Warnings(document), warning => warning.Contains("borders", StringComparison.Ordinal));

        CellProperties(table).AppendChild(new W.TableCellBorders(new OpenXmlMiscNode(XmlNodeType.Comment, "<!-- note -->")));

        Assert.Contains(Warnings(document), warning => warning.Contains("borders", StringComparison.Ordinal));
    }

    private static void Import(WordDocument document, string markdown, MarkdownWordExportOptions options) {
        options.Template = document;
        OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options.CreateReaderOptions()).ToWord(options);
    }

    private static W.TableCellProperties CellProperties(WordTable table) {
        W.TableCell cell = table._table.Descendants<W.TableCell>().Single();
        return cell.TableCellProperties ??= new W.TableCellProperties();
    }

    private static List<string> Warnings(WordDocument document) {
        var warnings = new List<string>();
        document.ToMarkdown(new WordMarkdownExportOptions { OnWarning = warnings.Add });
        return warnings;
    }

    // Parsed inside a wrapper the package doesn't know, the way it holds such markup when loaded, then detached.
    private static OpenXmlElement UntypedElement(string outerXml) {
        var wrapper = new OpenXmlUnknownElement("x", "wrapper", "urn:officeimo:tests:vendor") { InnerXml = outerXml };
        OpenXmlElement element = wrapper.FirstChild!;
        element.Remove();
        return element;
    }
}
