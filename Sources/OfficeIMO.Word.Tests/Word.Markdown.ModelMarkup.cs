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
    public void CellBordersHoldingOnlyAnXmlCommentRaiseTheBorderWarning() {
        using var source = WordDocument.Create();
        source.AddTable(1, 1, WordTableStyle.TableNormal);
        Assert.DoesNotContain(Warnings(source), warning => warning.Contains("borders", StringComparison.Ordinal));

        using WordDocument document = WordPackageXml.EditSavedAndLoad(source, package => {
            W.TableCell cell = package.MainDocumentPart!.Document!.Body!.Descendants<W.TableCell>().Single();
            (cell.TableCellProperties ??= new W.TableCellProperties())
                .AppendChild(new W.TableCellBorders(new OpenXmlMiscNode(XmlNodeType.Comment, "<!-- note -->")));
        });

        Assert.Contains(Warnings(document), warning => warning.Contains("borders", StringComparison.Ordinal));
    }

    private static void Import(WordDocument document, string markdown, MarkdownWordExportOptions options) {
        options.Template = document;
        OfficeIMO.Markdown.MarkdownDocument.Parse(markdown, options.CreateReaderOptions()).ToWord(options);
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
