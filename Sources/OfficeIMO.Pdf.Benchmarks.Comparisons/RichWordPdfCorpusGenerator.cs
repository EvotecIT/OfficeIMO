using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using System.Text.Json;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

internal sealed record RichWordPdfCorpusArtifacts(string DocxPath, string PdfPath, string ConversionReportPath);

internal static class RichWordPdfCorpusGenerator {
    private const int PageCount = 25;

    internal static RichWordPdfCorpusArtifacts Generate(string repositoryRoot, string outputDirectory) {
        Directory.CreateDirectory(outputDirectory);
        string docxPath = Path.Combine(outputDirectory, "officeimo-word-rich-25-page.docx");
        string pdfPath = Path.Combine(outputDirectory, "officeimo-word-rich-25-page.pdf");
        string conversionReportPath = Path.Combine(outputDirectory, "officeimo-word-rich-25-page.conversion.json");
        string imagePath = Path.Combine(repositoryRoot, "Assets", "Images", "Others", "Logo-evotec.png");

        using (WordDocument document = WordDocument.Create(docxPath)) {
            _ = document.PageSetup.Header;
            WordHeader? header = document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default);
            WordFooter? footer = document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default);
            if (header == null || footer == null) {
                throw new InvalidDataException("Word fixture did not create default header and footer parts.");
            }
            header.AddParagraph("OfficeIMO rich interoperability corpus");
            footer.AddParagraph("Generated benchmark fixture");

            for (int page = 1; page <= PageCount; page++) {
                document.AddParagraph($"RICH WORD CORPUS PAGE {page:D3}")
                    .Style(WordParagraphStyle.Heading1);
                document.AddParagraph(
                    "Deterministic operational evidence with Unicode: Zażółć gęślą jaźń.");

                WordTable table = document.AddTable(6, 4);
                string[] headings = { "Account", "Owner", "Amount", "Status" };
                for (int column = 0; column < headings.Length; column++) {
                    table.Rows[0].Cells[column].Paragraphs[0].Text = headings[column];
                }
                for (int row = 1; row < 6; row++) {
                    table.Rows[row].Cells[0].Paragraphs[0].Text = $"ACC-{page:D3}-{row:D2}";
                    table.Rows[row].Cells[1].Paragraphs[0].Text = $"Owner {(page + row) % 17:D2}";
                    table.Rows[row].Cells[2].Paragraphs[0].Text = (page * 1000M + row * 37.25M).ToString("0.00", System.Globalization.CultureInfo.InvariantCulture);
                    table.Rows[row].Cells[3].Paragraphs[0].Text = row % 3 == 0 ? "Review" : "Approved";
                }

                if (page == 1) {
                    WordChart chart = document.AddChart(OfficeChartType.BarClustered, new OfficeChartData(new List<string> { "Q1", "Q2", "Q3", "Q4" }, new[] {
                        new OfficeSeries("Completed", new double[] { 12, 19, 26, 31 }) { Color = OfficeColor.Blue },
                        new OfficeSeries("Pending", new double[] { 6, 5, 4, 3 }) { Color = OfficeColor.Orange }
                    }), new OfficeChartOptions { Title = "Quarterly delivery", Width = OfficeIMO.OfficeLength.Pixels(400), Height = OfficeIMO.OfficeLength.Pixels(240) });
                } else if (page == 2) {
                    WordSmartArt smartArt = document.AddSmartArt(global::OfficeIMO.Drawing.OfficeDiagramKind.Process);
                    smartArt.AddNode("Collect");
                    smartArt.AddNode("Validate");
                    smartArt.AddNode("Publish");
                } else if (page == 3) {
                    document.AddParagraph().AddImage(imagePath, OfficeIMO.OfficeLength.Pixels(120), OfficeIMO.OfficeLength.Pixels(60));
                    document.AddParagraph("Project link: ")
                        .AddHyperlink("OfficeIMO", new Uri("https://github.com/EvotecIT/OfficeIMO"), new WordHyperlinkOptions { ApplyStyle = true });
                }

                WordList list = document.AddList(WordListStyle.Bulleted);
                list.AddItem($"Page {page:D3} validates list layout");
                list.AddItem("The fixture is reproducible and contains no private data");
                if (page < PageCount) {
                    document.AddPageBreak();
                }
            }

            document.Save();
            var pdfOptions = new PdfCreateOptions { FontFamily = "Carlito" };
            pdfOptions.RegisterFontFamily(
                PdfStandardFont.Helvetica,
                new PdfEmbeddedFontFamily("Carlito", PdfBenchmarkAssets.CarlitoRegular));
            OfficeConversionReport saveResult = document.SaveAsPdf(pdfPath, new WordPdfExportOptions {
                PdfOptions = pdfOptions,
                DefaultTableBorders = true
            });
            string[] allowedDiagnosticCodes = {
                global::OfficeIMO.OfficeDiagnosticCodes.FontFamilySubstitution,
                global::OfficeIMO.OfficeDiagnosticCodes.ChartQuality,
                global::OfficeIMO.OfficeDiagnosticCodes.NativeSmartArtLayoutApproximated,
                "unsupported-font-ligature-substitution"
            };
            OfficeDiagnostic[] unexpectedWarnings = saveResult.Diagnostics
                .Where(warning => warning.Severity != OfficeDiagnosticSeverity.Information &&
                    !allowedDiagnosticCodes.Contains(warning.Code, StringComparer.Ordinal))
                .ToArray();
            if (unexpectedWarnings.Length > 0) {
                throw new InvalidOperationException(
                    "Rich Word PDF conversion reported an unexpected fidelity loss. " +
                    string.Join(" ", unexpectedWarnings.Select(static warning =>
                        $"{warning.Code} ({warning.Location}): {warning.Message}")));
            }
            WriteConversionReport(conversionReportPath, saveResult);
        }

        using (WordDocument reopened = WordDocument.Load(docxPath)) {
            if (reopened.Tables.Count < PageCount || reopened.Charts.Count != 1 || reopened.SmartArts.Count != 1) {
                throw new InvalidDataException(
                    $"Rich Word fixture lost source structure: tables={reopened.Tables.Count}, " +
                    $"charts={reopened.Charts.Count}, smartArt={reopened.SmartArts.Count}.");
            }
        }

        ValidateGeneratedPdf(pdfPath);

        return new RichWordPdfCorpusArtifacts(docxPath, pdfPath, conversionReportPath);
    }

    private static void ValidateGeneratedPdf(string pdfPath) {
        byte[] bytes = File.ReadAllBytes(pdfPath);
        var readOptions = new PdfLoadOptions { IncludeArtifactText = true };
        using var readDocumentStream = new MemoryStream(bytes, writable: false);
        using PdfDocument readDocument = PdfDocument.Load(readDocumentStream, readOptions);
        if (readDocument.Pages.Count != PageCount) {
            throw new InvalidDataException(
                $"Rich Word PDF has {readDocument.Pages.Count} pages; expected {PageCount}.");
        }

        string[] pageTexts = readDocument.Pages.Select(static page => page.ExtractText()).ToArray();
        string text = string.Join("\n", pageTexts);
        string[] requiredText = {
            "OfficeIMO rich interoperability corpus",
            "Generated benchmark fixture",
            "Quarterly delivery",
            "Q1",
            "Q2",
            "Q3",
            "Q4",
            "Project link",
            "OfficeIMO"
        };
        foreach (string marker in requiredText) {
            if (!text.Contains(marker, StringComparison.Ordinal)) {
                throw new InvalidDataException($"Rich Word PDF did not preserve required content '{marker}'.");
            }
        }

        foreach (string node in new[] { "Collect", "Validate", "Publish" }) {
            if (!pageTexts[1].Contains(node, StringComparison.Ordinal)) {
                throw new InvalidDataException($"Rich Word PDF did not preserve SmartArt node '{node}' on page 2.");
            }
        }

        using var openedStream = new MemoryStream(bytes, writable: false);
        using OfficeIMO.Pdf.PdfDocument opened = OfficeIMO.Pdf.PdfDocument.Load(openedStream, readOptions);
        if (opened.Images.GetPlacements().Count == 0) {
            throw new InvalidDataException("Rich Word PDF did not preserve its embedded image.");
        }

        const string expectedLink = "https://github.com/EvotecIT/OfficeIMO";
        PdfDocumentInfo info = opened.Inspect();
        if (!info.LinkUris.Contains(expectedLink, StringComparer.Ordinal)) {
            throw new InvalidDataException("Rich Word PDF did not preserve its external hyperlink annotation.");
        }
    }

    private static void WriteConversionReport(string path, OfficeConversionReport result) {
        var payload = new {
            result.Source,
            result.Target,
            result.OutputPath,
            result.ItemsWritten,
            elapsed = result.Elapsed,
            hasLoss = result.HasLoss,
            diagnostics = result.Diagnostics.Select(static diagnostic => new {
                diagnostic.Code,
                diagnostic.Format,
                diagnostic.Location,
                diagnostic.Message,
                severity = diagnostic.Severity.ToString(),
                lossKind = diagnostic.LossKind.ToString()
            })
        };
        File.WriteAllText(path, JsonSerializer.Serialize(payload, new JsonSerializerOptions { WriteIndented = true }));
    }
}
