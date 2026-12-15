using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Html;
using OfficeIMO.Word;
using OfficeIMO.Word.Html;
using System.Text;
using Xunit;
using M = DocumentFormat.OpenXml.Math;

namespace OfficeIMO.Tests {
    public partial class HtmlWordToHtml {
        [Fact]
        public void Test_WordToHtml_OutputBudgetMeasuresParsedMathMl() {
            using WordDocument document = WordDocument.Create();
            string equationText = new string('"', 1024) + new string('\'', 1024);
            document.AddParagraph().Edit(xml => xml.Append(
                new M.OfficeMath(new M.Run(new M.Text(equationText)))));
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            HtmlTextConversionResult bounded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = expected.Length
            });
            OfficeLimitExceededException exceeded = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = expected.Length - 1
                }));

            Assert.True(bounded.Succeeded);
            Assert.Equal(expected, bounded.RequireValue());
            string projectedMathMl = Assert.Single(document.Equations).ToMathMl();
            Assert.DoesNotContain("&quot;", projectedMathMl, StringComparison.Ordinal);
            Assert.DoesNotContain("&apos;", projectedMathMl, StringComparison.Ordinal);
            Assert.Equal("word-html-output-limit-exceeded", exceeded.Code);
            Assert.Equal("MaxOutputCharacters", exceeded.LimitName);
            Assert.Equal(expected.Length - 1L, exceeded.Limit);
            Assert.True(exceeded.Actual > exceeded.Limit);
            Assert.Equal($"Actual={exceeded.Actual}; Limit={exceeded.Limit}; Source=EquationMathMl", exceeded.Detail);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReservesVisibleRunArtifacts() {
            using WordDocument document = WordDocument.Create();
            var run = new Run();
            for (int index = 0; index < 1024; index++) {
                run.Append(new TabChar(), new CarriageReturn(), new Break(), new NoBreakHyphen(), new SoftHyphen());
            }
            document.AddParagraph().Edit(xml => xml.Append(run));

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = 4096
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.Contains("document.xml", exception.Detail, StringComparison.Ordinal);
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetReplacesPrechargedTextControlContent() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().AddStructuredDocumentTag(new string('"', 2048));
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            HtmlTextConversionResult bounded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                MaxOutputCharacters = expected.Length
            });

            Assert.True(bounded.Succeeded);
            Assert.Equal(expected, bounded.RequireValue());
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetDoesNotPrechargeTransformedRunFont() {
            using WordDocument document = WordDocument.Create();
            document.AddParagraph().Edit(xml => xml.Append(new Run(
                new RunProperties(new RunFonts { Ascii = new string('F', 2048) }),
                new Text("Visible content"))));
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                IncludeFontStyles = true
            }).RequireValue();

            HtmlTextConversionResult bounded = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                IncludeFontStyles = true,
                MaxOutputCharacters = expected.Length
            });

            Assert.True(bounded.Succeeded);
            Assert.Equal(expected, bounded.RequireValue());
        }

        [Fact]
        public void Test_WordToHtml_OutputBudgetMeasuresParsedInlineSvgMarkup() {
            using WordDocument document = WordDocument.Create();
            string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"10\" height=\"10\" viewBox=\"0 0 10 10\">" +
                         string.Concat(Enumerable.Repeat("<g/>", 512)) +
                         "</svg>";
            using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(svg))) {
                document.AddParagraph().AddImage(stream, width:null, height:null, new OfficeIMO.Word.WordImageOptions { FileName = "compact.svg" });
            }
            string expected = document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeDrawingReviewMetadata = false,
                DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None }
            }).RequireValue();

            OfficeLimitExceededException exception = Assert.Throws<OfficeLimitExceededException>(() =>
                document.ConvertToHtmlWithEvidence(new WordHtmlExportOptions {
                IncludeDrawingReviewMetadata = false,
                    DocumentOutput = { DefaultStyles = OfficeHtmlStyleDelivery.None },
                    MaxOutputCharacters = expected.Length - 1
                }));

            Assert.Equal("word-html-output-limit-exceeded", exception.Code);
            Assert.EndsWith("; Source=InlineSvg:serialized", exception.Detail, StringComparison.Ordinal);
            Assert.True(exception.Actual > exception.Limit);
        }
    }
}
