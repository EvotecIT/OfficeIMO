using System.Globalization;
using DocumentFormat.OpenXml;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Letter = UglyToad.PdfPig.Content.Letter;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace OfficeIMO.Tests;

[Collection("WordTests")]
public sealed class WordNativeCompressionAdmissionTests {
    [Theory]
    [InlineData("paragraph")]
    [InlineData("heading")]
    [InlineData("table")]
    public void SaveAsPdf_SourceJustificationAdmitsAnOtherwiseWrappedWordThroughItsRealCarrier(string owner) {
        List<Letter> natural = Assert.Single(Render(owner, W.JustificationValues.Left, 240D));
        double width = natural[natural.Count - 1].EndBaseLine.X - natural[0].StartBaseLine.X - 0.5D;
        Assert.True(Render(owner, W.JustificationValues.Left, width).Count > 1);
        List<Letter> actual = Assert.Single(Render(owner, W.JustificationValues.Both, width));
        Assert.Equal("Alphabetagamma", string.Concat(actual.Select(letter => letter.Value)));
        Assert.True(actual[actual.Count - 1].EndBaseLine.X - actual[0].StartBaseLine.X <
            natural[natural.Count - 1].EndBaseLine.X - natural[0].StartBaseLine.X - 0.1D);
    }

    private static List<List<Letter>> Render(string owner, W.JustificationValues alignment, double width) {
        using WordDocument document = WordDocument.Create();
        WordParagraph target;
        if (owner == "table") {
            WordTable table = document.AddTable(1, 1);
            table.LayoutMode = WordTableLayoutMode.Fixed;
            string twips = Math.Round(width * 20D).ToString(CultureInfo.InvariantCulture);
            table.Edit(t => t.TableProperties!.TableWidth = new W.TableWidth { Type = W.TableWidthUnitValues.Dxa, Width = twips });
            WordTableCell cell = table.Rows[0].Cells[0];
            cell.Width = WordTableWidth.Length(global::OfficeIMO.OfficeLength.Emus(checked((long)(int.Parse(twips, CultureInfo.InvariantCulture)) * 635)));
            cell.PaddingLeft = global::OfficeIMO.OfficeLength.Zero;
            cell.PaddingRight = global::OfficeIMO.OfficeLength.Zero;
            target = cell.Paragraphs[0];
        } else {
            target = document.AddParagraph();
            if (owner == "heading") target.Style(WordParagraphStyle.Heading1);
        }
        target.Edit(p => {
            p.RemoveAllChildren<W.Run>();
            p.ParagraphProperties ??= new W.ParagraphProperties();
            var properties = p.ParagraphProperties;
            properties.Justification = new W.Justification { Val = alignment };
            properties.SpacingBetweenLines = new W.SpacingBetweenLines { Before = "0", After = "0", Line = "280", LineRule = W.LineSpacingRuleValues.Exact };
            p.Append(new W.Run(new W.RunProperties(new W.RunFonts { Ascii = "Helvetica", HighAnsi = "Helvetica" },
                new W.FontSize { Val = "24" }), new W.Text("Alpha beta gam") { Space = SpaceProcessingModeValues.Preserve }));
            p.Append(new W.Run(new W.RunProperties(new W.RunFonts { Ascii = "Helvetica", HighAnsi = "Helvetica" },
                new W.Color { Val = "CC0000" }, new W.FontSize { Val = "24" }), new W.Text("ma")));
        });
        Assert.Empty(document.ValidateDocument());
        string authored = WordPartXml.Document(document).OuterXml;
        byte[] bytes = document.ConvertToPdfWithEvidence(new WordPdfExportOptions {
            IncludePageNumbers = false,
            PageSize = new OfficePageSize(OfficeIMO.OfficeLength.Points(owner == "table" ? 300D : width + 60D),OfficeIMO.OfficeLength.Points(300D)),
            Margins = OfficeInsets.Uniform(OfficeIMO.OfficeLength.Points(30D)),
            PdfOptions = { FontFamily = "Helvetica" }
        }).ToBytes();
        Assert.Equal(authored, WordPartXml.Document(document).OuterXml);
        Assert.Empty(document.ValidateDocument());
        string? output = Environment.GetEnvironmentVariable("OFFICEIMO_PDF_ENGINE_PROOF_OUTPUT");
        if (!string.IsNullOrWhiteSpace(output)) {
            Directory.CreateDirectory(output!);
            File.WriteAllBytes(Path.Combine(output!, "word-" + owner + "-" + alignment + "-"
                + width.ToString("F3", CultureInfo.InvariantCulture) + "-" + Guid.NewGuid().ToString("N") + ".pdf"), bytes);
        }
        using var pdf = PdfPigDocument.Open(bytes);
        return pdf.GetPages().SelectMany(page => page.Letters.Where(letter => !string.IsNullOrWhiteSpace(letter.Value))
            .GroupBy(letter => Math.Round(letter.StartBaseLine.Y, 2)).Select(line => line.OrderBy(letter => letter.StartBaseLine.X).ToList())).ToList();
    }
}
