using OfficeIMO;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;
using OfficeIMO.Excel;

internal static class ConversionBatchScenario {
    internal static async Task RunAsync(string root) {
        string input = Path.Combine(root, "batch-input");
        string output = Path.Combine(root, "batch-output");
        string state = Path.Combine(root, "batch-state");
        Directory.CreateDirectory(input);
        File.WriteAllText(Path.Combine(input, "literal.txt"), "Native checkpoint text");
        File.WriteAllText(Path.Combine(input, "html.html"), "<p>Native checkpoint HTML</p>");
        File.WriteAllText(Path.Combine(input, "markdown.md"), "# Native checkpoint Markdown");
        File.WriteAllText(Path.Combine(input, "rtf.rtf"), "{\\rtf1\\ansi Native checkpoint RTF}");
        using (var word = OfficeIMO.Word.WordDocument.Create(Path.Combine(input, "word.docx"))) {
            word.AddParagraph("Native checkpoint Word"); word.Save();
        }
        using (var excel = OfficeIMO.Excel.ExcelDocument.Create(Path.Combine(input, "excel.xlsx"))) {
            excel.AddSheet("Data").Cell(1, 1).Value("Native checkpoint Excel"); excel.Save();
        }
        using (var slides = OfficeIMO.PowerPoint.PowerPointDocument.Create(Path.Combine(input, "slides.pptx"))) {
            slides.AddSlide().AddTextBox("Native checkpoint slide",global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(500),global::OfficeIMO.OfficeLength.Points(60)); slides.Save();
        }
        const string password = "Native smoke output password";
        var request = new OfficeBatchOptions {
            InputDirectory = input, OutputDirectory = output, ResumeFrom = Path.Combine(state, "batch.json"),
            ConversionOptions = new() {
                PlainTextPdf = new() { PdfOptions = new PdfCreateOptions().Encryption(password, "Native smoke owner password") },
                WordPdf = new() { PdfOptions = { Properties = { Title = "Native Word" } } },
                ExcelPdf = new() { IncludeSheetHeadings = true },
                PowerPointPdf = new() { Content = OfficeIMO.PowerPoint.Pdf.PowerPointPdfContent.Default | OfficeIMO.PowerPoint.Pdf.PowerPointPdfContent.HiddenSlides },
                HtmlPdf = new() { InteractiveFormControls = false },
                MarkdownPdf = new() { PdfOptions = { Properties = { Title = "Native Markdown" } } },
                RouteOptions = new OfficeWorkflowRouteOptions { Rtf = new() { Content = OfficeIMO.Rtf.Pdf.RtfPdfContent.Default | OfficeIMO.Rtf.Pdf.RtfPdfContent.HiddenText, PdfOptions = new PdfCreateOptions { DefaultFontSize = OfficeLength.Points(14), Theme = OfficeTheme.Modern,
                    DefaultTextColor = OfficeColor.FromNormalizedRgb(0.123456, 0.3, 0.6) } } }
            }
        };
        OfficeWorkflow.RegisterConversions();
        var items = new BatchItems();
        OfficeBatchReport first = await OfficeConverter.ConvertBatchAsync(request, items);
        if (first.Summary.Completed != 7 || first.Summary.Failed != 0) throw new InvalidOperationException("Native checkpoint conversion failed: " + items.Summary);
        foreach (string file in Directory.GetFiles(output, "*.pdf")) {
            using var pdf = PdfDocument.Load(file, new PdfLoadOptions { Password = password });
            if (pdf.Read().Pages.Count == 0) throw new InvalidOperationException("Native batch produced an empty PDF.");
        }
        OfficeBatchReport resumed = await OfficeConverter.ConvertBatchAsync(request);
        if (resumed.Summary.Reused != 7 || resumed.Summary.Failed != 0) throw new InvalidOperationException("Native checkpoint reuse failed.");
        OfficeConversionOptions changedText = request.ConversionOptions.Clone();
        changedText.PlainTextPdf!.PdfOptions!.DefaultFontSize += OfficeLength.Emus(1);
        OfficeBatchReport textRejected = await OfficeConverter.ConvertBatchAsync(request with { ConversionOptions = changedText });
        if (textRejected.Summary.Failed != 1 || textRejected.Summary.Reused != 6)
            throw new InvalidOperationException("Native checkpoint reused changed text geometry.");
        OfficeConversionOptions changedRtf = request.ConversionOptions.Clone();
        var registered = (OfficeWorkflowRouteOptions)changedRtf.RouteOptions!;
        registered.Rtf!.PdfOptions!.DefaultFontSize += OfficeLength.Emus(1);
        OfficeBatchReport rtfRejected = await OfficeConverter.ConvertBatchAsync(request with { ConversionOptions = changedRtf });
        if (rtfRejected.Summary.Failed != 1 || rtfRejected.Summary.Reused != 6)
            throw new InvalidOperationException("Native checkpoint reused changed registered-route geometry.");
        OfficeConversionOptions changedColor = request.ConversionOptions.Clone();
        var colored = (OfficeWorkflowRouteOptions)changedColor.RouteOptions!;
        colored.Rtf!.PdfOptions!.DefaultTextColor = OfficeColor.FromNormalizedRgb(0.12345601, 0.3, 0.6);
        OfficeBatchReport colorRejected = await OfficeConverter.ConvertBatchAsync(request with { ConversionOptions = changedColor });
        if (colorRejected.Summary.Failed != 1 || colorRejected.Summary.Reused != 6)
            throw new InvalidOperationException("Native checkpoint reused changed normalized color precision.");
        Console.WriteLine("PASS | Native conversion batch: seven format option bags, encrypted TXT, verified reuse and exact physical/color settings rejection.");
    }

    private sealed class BatchItems : IProgress<OfficeBatchItemReport> {
        internal string Summary = string.Empty;
        public void Report(OfficeBatchItemReport item) {
            if (item.Status != OfficeBatchItemStatus.Completed) lock (this) Summary += item.Summary + "\n";
        }
    }
}
