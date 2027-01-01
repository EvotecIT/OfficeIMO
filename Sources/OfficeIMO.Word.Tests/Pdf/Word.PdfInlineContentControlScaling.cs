using System.Diagnostics;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using PdfCore = OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using M = DocumentFormat.OpenXml.Math;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class WordPdfInlineContentControlTests {
#if WORD_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
    [Trait("Category", "WordPerformanceEvidence")]
#endif
    [Fact]
    public void ManyInlineControlsInOneParagraphConvertInLinearTime() {
#if WORD_PERFORMANCE_EVIDENCE
        const int controlCount = 6000;
#else
        const int controlCount = 24;
#endif
        // The paragraph has no properties of its own, like many paragraphs Word writes.
        using WordDocument source = CreateDocument(false, out WordParagraph paragraph);
        var expected = new List<(string Name, string Kind, string Value)>();
        for (int index = 0; index < controlCount; index++) {
            if (index % 3 == 0) {
                DateTime date = new DateTime(2026, 1, 1).AddDays(index % 365);
                paragraph.AddDatePicker(date, tag: "Date" + index);
                expected.Add(("Date" + index, "date", date.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture)));
            } else if (index % 3 == 1) {
                bool isChecked = index % 2 == 0;
                paragraph.AddCheckBox(isChecked, tag: "Check" + index);
                expected.Add(("Check" + index, "check", isChecked ? "Yes" : "Off"));
            } else {
                string selected = "Option " + (index % 2);
                WordDropDownList dropdown = paragraph.AddDropDownList(new[] { "Option 0", "Option 1" }, tag: "Choice" + index);
                dropdown.SelectedValue = selected;
                expected.Add(("Choice" + index, "choice", selected));
            }
            paragraph.AddText(" ");
        }
        // A control stays in its line beside math too.
        WordParagraph math = source.AddParagraph();
        AddText(math, "MATHLEAD ", null);
        math.Edit(p => p.Append(new M.OfficeMath(new M.Run(new M.Text("x")))));
        math.AddDatePicker(new DateTime(2026, 3, 4), tag: "MathDate");
        WordParagraph plain = source.AddParagraph();
        AddText(plain, "PLAINLEAD ", null);
        plain.AddDatePicker(new DateTime(2026, 3, 5), tag: "PlainDate");

        byte[] docx = source.ToBytes();
        using WordDocument loaded = WordDocument.Load(new MemoryStream(docx));
        var stopwatch = Stopwatch.StartNew();
        byte[] bytes = loaded.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes();
        stopwatch.Stop();

        IReadOnlyList<PdfCore.PdfFormField> fields = PdfCore.PdfInspector.Inspect(bytes).FormFields;
        Assert.Equal(expected.Select(control => control.Name).Concat(new[] { "MathDate", "PlainDate" }),
            fields.Select(field => field.Name));
        for (int index = 0; index < controlCount; index++) {
            PdfCore.PdfFormField field = fields[index];
            // A control that meets the end of a line keeps one field with a widget on each line.
            Assert.NotEmpty(field.Widgets);
            if (expected[index].Kind == "date") Assert.True(field.IsTextField);
            else if (expected[index].Kind == "check") Assert.True(field.IsCheckBox);
            else Assert.True(field.IsChoiceField);
            Assert.Equal(expected[index].Value, field.Value);
        }

        PdfCore.PdfFormWidget mathWidget = Assert.Single(fields[controlCount].Widgets);
        PdfCore.PdfFormWidget plainWidget = Assert.Single(fields[controlCount + 1].Widgets);
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        var mathLead = Assert.Single(pdf.GetPage(mathWidget.PageNumber!.Value).GetWords(), word => word.Text == "MATHLEAD");
        var plainLead = Assert.Single(pdf.GetPage(plainWidget.PageNumber!.Value).GetWords(), word => word.Text == "PLAINLEAD");
        // The equation between them is a letter of its own, beside the lead text or joined to it.
        var equation = Assert.Single(pdf.GetPage(mathWidget.PageNumber!.Value).Letters, letter =>
            letter.Value is "x" or "\U0001D465" && Math.Abs(letter.StartBaseLine.Y - mathLead.Letters[0].StartBaseLine.Y) < 6D);
        Assert.True(mathWidget.X1 >= equation.EndBaseLine.X - .1D, "The control beside math should follow the equation.");
        Assert.InRange(mathLead.BoundingBox.Bottom, mathWidget.Y1, mathWidget.Y2);
        Assert.True(plainWidget.X1 > plainLead.BoundingBox.Right, "The control without math should follow its text.");
        Assert.InRange(plainLead.BoundingBox.Bottom, plainWidget.Y1, plainWidget.Y2);
#if WORD_PERFORMANCE_EVIDENCE
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10), $"Conversion took {stopwatch.Elapsed}.");
#endif
    }
}
