using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordOdtTextControlTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void TextControlKeepsTheFormattingOfItsRuns(bool plainText, bool inTableCell) {
        var withControl = ConvertedSpans(plainText, inTableCell);
        var withoutControl = ConvertedSpans(null, inTableCell);

        Assert.Equal(withoutControl, withControl);
        Assert.Contains(withControl, span => span.Bold && span.Text.StartsWith("draft", StringComparison.Ordinal));
    }

    // null: the same runs without a control; true: a plain text control; false: a rich text control.
    private static (string Text, bool Bold)[] ConvertedSpans(bool? plainText, bool inTableCell) {
        using WordDocument source = WordDocument.Create();
        WordParagraph paragraph;
        if (inTableCell) {
            paragraph = source.AddTable(1, 1).Rows[0].Cells[0].Paragraphs[0];
        } else {
            paragraph = source.AddParagraph();
        }
        paragraph.AddText("Status: ");
        paragraph.Edit(xml => {
            var runs = new Run[] {
                new Run(new Text("Value (") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                new Run(new RunProperties(new Bold()), new Text("draft"), new Break(), new Text("copy")),
                new Run(new Text(")"))
            };
            if (plainText == null) {
                xml.Append(runs);
                return;
            }
            var properties = new SdtProperties(new SdtAlias { Val = "Status" });
            if (plainText == true) properties.Append(new SdtContentText());
            xml.Append(new SdtRun(properties, new SdtContentRun(runs)));
        });

        OdtDocument converted = OdtDocument.Load(new MemoryStream(source.ConvertToOpenDocumentWithEvidence().Value.ToBytes()));
        OdtParagraph result = inTableCell
            ? Assert.Single(Assert.Single(Assert.Single(Assert.Single(converted.Tables).Rows).Cells).Paragraphs)
            : Assert.Single(converted.Paragraphs);
        Assert.Equal("Status: Value (draft\ncopy)", result.Text);
        return result.Spans.Select(span => (span.Text, span.Bold == true)).ToArray();
    }
}
