using System.Xml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Office2010.Word;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

/// <summary>
/// Word content keeps its HTML export when the markup around it changes without changing what it is: an XML comment
/// between paragraph children, a reference, ruby, run or hyperlink the package holds untyped, a typed element of another
/// class under the same name, text moved into a selected alternate branch, and a control wrapped in a conflict mark.
/// </summary>
public sealed class HtmlWordMarkupPlacementTests {
    private const string MathMarkup =
        "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath>";

    [Fact]
    public void AnXmlCommentBeforeAnInlineEquationKeepsTheEquationInPlace() {
        using var document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph("Before");
        paragraph.AddEquation(MathMarkup);
        paragraph.AddText("After");
        string expected = document.ToHtml();

        paragraph.Edit(sdkParagraph => {
            OpenXmlElement math = sdkParagraph.ChildElements.First(child => child.LocalName == "oMath");
            sdkParagraph.InsertBefore(new OpenXmlMiscNode(XmlNodeType.Comment, "<!--note-->"), math);
        });
        string actual = document.ToHtml();

        Assert.Equal(expected, actual);
        int before = actual.IndexOf("Before", StringComparison.Ordinal);
        int equation = actual.IndexOf("<math", StringComparison.Ordinal);
        int after = actual.IndexOf("After", StringComparison.Ordinal);
        Assert.True(before >= 0 && before < equation && equation < after, actual);
    }

    [Fact]
    public void DeletedTextInTheSelectedFallbackStaysInTheOriginalView() {
        using var document = WordDocument.Create();
        document.AddParagraph("Prefix ").AddDeletedText("old wording", "Reviewer");
        var options = new WordHtmlExportOptions { TrackedChangePolicy = WordTrackedChangeExportPolicy.Original };
        string expected = document.ToHtml(options);

        WordPartXml.EditBody(document, bodyXml => {
            W.DeletedText deleted = bodyXml
                .Descendants<W.DeletedText>().Single();
            OpenXmlElement run = deleted.Parent!;
            deleted.Remove();
            var fallback = new AlternateContentFallback();
            fallback.AppendChild(deleted);
            var alternate = new AlternateContent();
            alternate.AppendChild(new AlternateContentChoice { Requires = "unsupported" });
            alternate.AppendChild(fallback);
            run.AppendChild(alternate);
        });
        string actual = document.ToHtml(options);

        Assert.Equal(expected, actual);
        Assert.Contains("old wording", actual, StringComparison.Ordinal);
    }

    private static bool ExportsWithin(WordDocument document, int limit) {
        try {
            document.ToHtml(new WordHtmlExportOptions { MaxDocumentElements = limit });
            return true;
        } catch (HtmlConversionLimitException) {
            return false;
        }
    }
}
