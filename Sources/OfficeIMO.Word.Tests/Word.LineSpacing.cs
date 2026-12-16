using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Tests;

/// <summary>
/// Tests adjusting line spacing settings on paragraphs.
/// </summary>
public partial class Word {
    /// <summary>
    /// Creates a document and verifies various line spacing options.
    /// </summary>
    [Fact]
    public void Test_CreatingWordDocumentWithLineRules() {
        var filePath = Path.Combine(_directoryWithFiles, "CreatedDocumentWithLineRules.docx");
        using (var document = WordDocument.Create(filePath)) {
            var par00 = document.AddParagraph("My declaration 1");
            par00.SpacingAfter = global::OfficeIMO.OfficeLength.Zero;
            par00.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;

            var par01 = document.AddParagraph("My declaration 2");
            par01.SpacingAfter = global::OfficeIMO.OfficeLength.Points(2.5D);
            par01.SpacingBefore = global::OfficeIMO.OfficeLength.Zero;

            var par02 = document.AddParagraph("My declaration 3");
            par02.LineSpacing = global::OfficeIMO.OfficeLineSpacing.Exact(global::OfficeIMO.OfficeLength.Emus(checked((long)(360) * 635)));


            Assert.Equal(0, checked((int?)(par00.SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(par00.SpacingBefore?.ToTwips())));

            Assert.Equal(50, checked((int?)(par01.SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(par01.SpacingBefore?.ToTwips())));

            Assert.Equal(360, par02.NativeLineSpacingValue);
            Assert.Equal(WordLineSpacingRule.Exact, par02.NativeLineSpacingRule);

            Assert.Equal(0, checked((int?)(document.Paragraphs[0].SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(document.Paragraphs[0].SpacingBefore?.ToTwips())));

            Assert.Equal(50, checked((int?)(document.Paragraphs[1].SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(document.Paragraphs[1].SpacingBefore?.ToTwips())));

            Assert.Equal(360, document.Paragraphs[2].NativeLineSpacingValue);
            Assert.Equal(WordLineSpacingRule.Exact, document.Paragraphs[2].NativeLineSpacingRule);
            Assert.True(document.Paragraphs[2].Text == "My declaration 3");

            Assert.Equal(3, document.Paragraphs.Count);

            document.Save();
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithLineRules.docx"))) {
            Assert.Equal(0, checked((int?)(document.Paragraphs[0].SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(document.Paragraphs[0].SpacingBefore?.ToTwips())));

            Assert.Equal(50, checked((int?)(document.Paragraphs[1].SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(document.Paragraphs[1].SpacingBefore?.ToTwips())));

            Assert.Equal(360, document.Paragraphs[2].NativeLineSpacingValue);
            Assert.Equal(WordLineSpacingRule.Exact, document.Paragraphs[2].NativeLineSpacingRule);
            Assert.True(document.Paragraphs[2].Text == "My declaration 3");

            var par02 = document.AddParagraph("My declaration 4");
            par02.LineSpacing = global::OfficeIMO.OfficeLineSpacing.AtLeast(global::OfficeIMO.OfficeLength.Emus(checked((long)(250) * 635)));

            document.Save();
        }

        using (var document = WordDocument.Load(Path.Combine(_directoryWithFiles, "CreatedDocumentWithLineRules.docx"))) {
            Assert.Equal(0, checked((int?)(document.Paragraphs[0].SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(document.Paragraphs[0].SpacingBefore?.ToTwips())));

            Assert.Equal(50, checked((int?)(document.Paragraphs[1].SpacingAfter?.ToTwips())));
            Assert.Equal(0, checked((int?)(document.Paragraphs[1].SpacingBefore?.ToTwips())));

            Assert.Equal(360, document.Paragraphs[2].NativeLineSpacingValue);
            Assert.Equal(WordLineSpacingRule.Exact, document.Paragraphs[2].NativeLineSpacingRule);
            Assert.True(document.Paragraphs[2].Text == "My declaration 3");

            Assert.Equal(250, document.Paragraphs[3].NativeLineSpacingValue);
            Assert.Equal(WordLineSpacingRule.AtLeast, document.Paragraphs[3].NativeLineSpacingRule);
            Assert.True(document.Paragraphs[3].Text == "My declaration 4");

        }
    }
}
