using OfficeIMO.Pdf.Word;
using OfficeIMO.Pdf.Excel;
using OfficeIMO.Pdf.PowerPoint;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odp.Pdf;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Ocr;
using OfficeIMO.Pdf.Ocr;
using OfficeIMO.PowerPoint.Pdf;
using OfficeIMO.Word.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using S = DocumentFormat.OpenXml.Spreadsheet;
using PdfCore = OfficeIMO.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfReverseConversionScorecardTests {
    [Fact]
    public void Scorecard_ExecutesEveryCrossProducerReverseConversion() {
        string repositoryRoot = FindRepositoryRoot();
        using JsonDocument scorecard = JsonDocument.Parse(File.ReadAllBytes(
            Path.Combine(repositoryRoot, "Docs", "pdf-reverse-conversion-scorecard.json")));
        JsonElement root = scorecard.RootElement;
        JsonElement[] producers = root.GetProperty("producers").EnumerateArray().ToArray();
        JsonElement[] routes = root.GetProperty("routes").EnumerateArray().ToArray();
        string[] routeIds = routes
            .Select(static route => route.GetProperty("id").GetString()!)
            .ToArray();

        Assert.Equal(15, producers.Length);
        Assert.Equal(new[] {
            "pdf-to-docx", "pdf-to-html", "pdf-to-xlsx", "pdf-to-pptx",
            "pdf-to-odt", "pdf-to-ods", "pdf-to-odp", "pdf-to-png"
        }, routeIds);
        Assert.Equal(producers.Length * routeIds.Length, root.GetProperty("matrixCases").GetInt32());

        var executed = new HashSet<string>(StringComparer.Ordinal);
        foreach (JsonElement producer in producers) {
            string producerId = producer.GetProperty("id").GetString()!;
            string sourcePath = Path.Combine(repositoryRoot, producer.GetProperty("path").GetString()!.Replace('/', Path.DirectorySeparatorChar));
            Assert.True(File.Exists(sourcePath), "Missing scorecard fixture: " + sourcePath);
            byte[] source = File.ReadAllBytes(sourcePath);
            PdfCore.PdfDocumentReadResult logical = PdfCore.PdfDocumentReadResult.Load(source);
            Assert.NotEmpty(logical.Pages);
            // The routes put a word divided at the end of a line together again.
            HashSet<string> sourceTokens = GetTokens(string.Join(" ", logical.Pages.Select(static page =>
                PdfCore.PdfLogicalInlineText.JoinLines(page.TextBlocks, page.TextBlocks.Select(static block => block.Text).ToArray()))));
            Assert.True(sourceTokens.Count > 0,
                "No source tokens were extracted for scorecard producer '" + producerId + "'. Page artifacts: " +
                string.Join(", ", logical.Pages.Select(static page =>
                    page.PageNumber + ": runs=" + page.Analysis.DecodedRuns.Count +
                    ", words=" + page.Analysis.Words.Count +
                    ", lines=" + page.Analysis.Lines.Count +
                    ", blocks=" + page.TextBlocks.Count)));
            bool expectedTables = producer.GetProperty("expectedTables").GetBoolean();
            if (expectedTables) Assert.NotEmpty(logical.Tables);

            foreach (JsonElement routeConfiguration in routes) {
                string route = routeConfiguration.GetProperty("id").GetString()!;
                Assert.True(executed.Add(producerId + ":" + route));
                ExecuteAndReopen(routeConfiguration, source, logical, sourceTokens, expectedTables);
            }
        }

        Assert.Equal(120, executed.Count);
    }

    [Fact]
    public void Scorecard_RecoversTheOfficeFilesThatProducersExported() {
        string repositoryRoot = FindRepositoryRoot();
        using JsonDocument scorecard = JsonDocument.Parse(File.ReadAllBytes(
            Path.Combine(repositoryRoot, "Docs", "pdf-reverse-conversion-scorecard.json")));
        JsonElement[] originals = scorecard.RootElement.GetProperty("officeOriginals").EnumerateArray().ToArray();
        Assert.Equal(9, originals.Length);

        foreach (JsonElement item in originals) {
            string id = item.GetProperty("id").GetString()!;
            byte[] original = File.ReadAllBytes(Path.Combine(repositoryRoot, item.GetProperty("original").GetString()!));
            using PdfCore.PdfDocument pdf = PdfCore.PdfDocument.Load(Path.Combine(repositoryRoot, item.GetProperty("path").GetString()!));
            using var recovered = new MemoryStream();
            string extension = Path.GetExtension(item.GetProperty("original").GetString()!);
            if (extension == ".docx") pdf.SaveAsWord(recovered);
            else if (extension == ".xlsx") pdf.SaveAsExcel(recovered);
            else pdf.SaveAsPowerPoint(recovered);

            Dictionary<string, List<string>> expected = ReadOfficeContent(original, extension);
            Dictionary<string, List<string>> actual = ReadOfficeContent(recovered.ToArray(), extension);
            foreach (JsonProperty minimum in item.GetProperty("minimumRecall").EnumerateObject()) {
                List<string> remaining = actual[minimum.Name];
                Assert.NotEmpty(expected[minimum.Name]);
                string[] missing = expected[minimum.Name].Where(value => !remaining.Remove(value)).ToArray();
                double recall = 1D - missing.Length / (double)expected[minimum.Name].Count;
                Assert.True(recall >= minimum.Value.GetDouble(),
                    id + " recovered " + recall.ToString("P1", System.Globalization.CultureInfo.InvariantCulture) + " of its " + minimum.Name + ". Missing: " + string.Join(" | ", missing));
            }
        }
    }

    private static Dictionary<string, List<string>> ReadOfficeContent(byte[] file, string extension) {
        using var stream = new MemoryStream(file);
        var content = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        if (extension == ".docx") {
            using WordprocessingDocument package = WordprocessingDocument.Open(stream, false);
            content["paragraphs"] = WordTexts(package.MainDocumentPart!.Document!.Body!);
            content["footnotes"] = package.MainDocumentPart.FootnotesPart?.Footnotes?.Elements<DocumentFormat.OpenXml.Wordprocessing.Footnote>()
                .Where(static note => note.Type == null || note.Type.Value == DocumentFormat.OpenXml.Wordprocessing.FootnoteEndnoteValues.Normal)
                .Select(static note => string.Join("|", WordTexts(note))).ToList() ?? new List<string>();
        } else if (extension == ".xlsx") {
            using SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false);
            content["typedNumbers"] = package.WorkbookPart!.WorksheetParts.SelectMany(static part => part.Worksheet!.Descendants<S.Cell>())
                .Where(static cell => cell.CellValue != null && (cell.DataType == null || cell.DataType.Value == S.CellValues.Number))
                .Select(static cell => double.Parse(cell.CellValue!.Text, System.Globalization.CultureInfo.InvariantCulture)
                    .ToString("G6", System.Globalization.CultureInfo.InvariantCulture))
                .ToList();
        } else {
            using PresentationDocument package = PresentationDocument.Open(stream, false);
            content["paragraphs"] = package.PresentationPart!.SlideParts.SelectMany(static part => part.Slide!.Descendants<A.Paragraph>())
                .Where(static paragraph => !paragraph.Ancestors<A.Table>().Any())
                .Select(static paragraph => Normalize(string.Concat(paragraph.Descendants<A.Text>().Select(static text => text.Text))))
                .Where(static text => text.Length > 0).ToList();
        }
        return content;

        static List<string> WordTexts(DocumentFormat.OpenXml.OpenXmlElement container) => container.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>()
            .Select(static paragraph => Normalize(string.Concat(paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(static text => text.Text))))
            .Where(static text => text.Length > 0).ToList();

        static string Normalize(string text) => Regex.Replace(text, @"\s+", " ").Trim();
    }

    [Fact]
    public async System.Threading.Tasks.Task Scorecard_ExecutesScannedMixedEncryptedAndMalformedEvidence() {
        string repositoryRoot = FindRepositoryRoot();
        using JsonDocument scorecard = JsonDocument.Parse(File.ReadAllBytes(
            Path.Combine(repositoryRoot, "Docs", "pdf-reverse-conversion-scorecard.json")));
        JsonElement[] stressCases = scorecard.RootElement.GetProperty("stressCases").EnumerateArray().ToArray();
        Assert.Equal(new[] { "scanned", "mixed-content", "encrypted", "malformed" },
            stressCases.Select(static item => item.GetProperty("kind").GetString()).ToArray());
        Assert.All(stressCases, item => Assert.NotEmpty(item.GetProperty("requiredEvidence").EnumerateArray()));

        byte[] scanned = PdfCore.PdfDocument.Create()
            .Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 220, 90, altText: "Scanned source")
            .ToBytes();
        var scannedProvider = new ScorecardOcrProvider(request => Result(new[] {
            OcrAt(request, "Scanned", 36, 120, 52, 14),
            OcrAt(request, "invoice", 96, 120, 44, 14)
        }));
        PdfOcrMergeResult scannedResult = await PdfCore.PdfDocument.Load(new System.IO.MemoryStream(scanned)).ReadWithOcrAsync(scannedProvider);
        Assert.Empty(scannedResult.NativeDocument.TextBlocks);
        Assert.Equal(2, scannedResult.AcceptedWordCount);
        Assert.All(scannedResult.Document.TextBlocks, block => Assert.Equal(PdfCore.PdfLogicalContentSourceKind.Ocr, block.SourceKind));
        using (OfficeIMO.Word.WordDocument word = (scannedResult.Document.ConvertToWordWithEvidence()).Value) {
            using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(word.ToBytes()), false);
            Assert.Contains("Scanned invoice", package.MainDocumentPart!.Document!.InnerText, StringComparison.Ordinal);
        }

        byte[] mixed = PdfCore.PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Native retained"))
            .Image(PdfPngTestImages.CreateRgbPng(120, 140, 160), 100, 40, altText: "Mixed source")
            .ToBytes();
        PdfCore.PdfSelectionQuad nativeQuad = PdfCore.PdfPageInteractionMap.Create(mixed, 1).TextRegions[0].Quad;
        var mixedProvider = new ScorecardOcrProvider(request => Result(new[] {
            OcrAt(request, "duplicate", nativeQuad.Left, nativeQuad.Top, nativeQuad.Width, nativeQuad.Height),
            OcrAt(request, "OCR-retained", 36, 260, 74, 14)
        }));
        PdfOcrMergeResult mixedResult = await PdfCore.PdfDocument.Load(new System.IO.MemoryStream(mixed)).ReadWithOcrAsync(mixedProvider);
        Assert.Equal(1, mixedResult.Pages[0].RejectedNativeOverlapCount);
        Assert.Contains(mixedResult.Document.TextBlocks, block => block.SourceKind == PdfCore.PdfLogicalContentSourceKind.Native && block.Text.Contains("Native retained", StringComparison.Ordinal));
        Assert.Contains(mixedResult.Document.TextBlocks, block => block.SourceKind == PdfCore.PdfLogicalContentSourceKind.Ocr && block.Text.Contains("OCR-retained", StringComparison.Ordinal));

        byte[] encrypted = PdfCore.PdfDocument.Create(new PdfCore.PdfCreateOptions().Encryption("open", "owner"))
            .Paragraph(paragraph => paragraph.AddText("Credentialed conversion"))
            .ToBytes();
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => PdfCore.PdfDocumentReadResult.Load(encrypted)).Reason);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfCore.PdfDocumentReadResult.Load(encrypted, null, new PdfCore.PdfLoadOptions { Password = "wrong" })).Reason);
        PdfCore.PdfDocumentReadResult decrypted = PdfCore.PdfDocumentReadResult.Load(encrypted, null, new PdfCore.PdfLoadOptions { Password = "open" });
        Assert.Contains(decrypted.TextBlocks, block => block.Text.Contains("Credentialed conversion", StringComparison.Ordinal));
        Assert.Contains("Credentialed", decrypted.ToHtml(), StringComparison.Ordinal);

        JsonElement malformedCase = stressCases.Single(static item => item.GetProperty("kind").GetString() == "malformed");
        string malformedPath = Path.Combine(repositoryRoot, malformedCase.GetProperty("path").GetString()!.Replace('/', Path.DirectorySeparatorChar));
        byte[] malformed = File.ReadAllBytes(malformedPath);
        PdfCore.PdfDocumentReadResult recovered = PdfCore.PdfDocumentReadResult.Load(malformed);
        Assert.NotEmpty(recovered.Pages);
        Assert.Contains("<!doctype html", recovered.ToHtml(), StringComparison.OrdinalIgnoreCase);
        byte[] recoveredPng = PdfCore.PdfPageImageRenderer.RenderPageAsPng(malformed);
        AssertPng(recoveredPng);
    }

    [Fact]
    public async System.Threading.Tasks.Task OcrTextUsesBlockFontSizeAndPageUserUnitWhenRunsHaveNoSourceSpan() {
        byte[] scanned = WithUserUnit(
            PdfCore.PdfDocument.Create()
                .Image(PdfPngTestImages.CreateRgbPng(230, 230, 230), 220, 90, altText: "Scaled OCR source")
                .ToBytes(),
            2D);
        var provider = new ScorecardOcrProvider(request => Result(new[] {
            OcrAt(request, "Scaled OCR", 36, 120, 72, 14)
        }));

        PdfOcrMergeResult result = await PdfCore.PdfDocument.Load(new System.IO.MemoryStream(scanned)).ReadWithOcrAsync(provider);
        PdfCore.PdfLogicalTextBlock block = Assert.Single(result.Document.TextBlocks);
        Assert.True(block.FontSize > 0D);
        Assert.All(block.Runs, static run => Assert.Null(run.SourceSpan));

        using OfficeIMO.Word.WordDocument word = (result.Document.ConvertToWordWithEvidence()).Value;
        OfficeIMO.Word.WordParagraph paragraph = Assert.Single(word.Paragraphs, candidate =>
            candidate.Text.Contains("Scaled OCR", StringComparison.Ordinal));
        Assert.True(paragraph.FontSize.HasValue);
        Assert.Equal(block.FontSize * 2D, paragraph.FontSize!.Value.ToPoints(), 6);
    }

    private static void ExecuteAndReopen(
        JsonElement routeConfiguration,
        byte[] source,
        PdfCore.PdfDocumentReadResult logical,
        HashSet<string> sourceTokens,
        bool expectedTables) {
        string route = routeConfiguration.GetProperty("id").GetString()!;
        switch (route) {
            case "pdf-to-docx":
                using (OfficeIMO.Word.WordDocument document = (logical.ConvertToWordWithEvidence()).Value) {
                    using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
                    DocumentFormat.OpenXml.Wordprocessing.Body body = Assert.IsType<DocumentFormat.OpenXml.Wordprocessing.Body>(package.MainDocumentPart?.Document?.Body);
                    // Styled fragments are adjacent within a paragraph. Adding spaces
                    // between Word runs changes words that the document preserves.
                    // The text of a footnote is stored beside the body.
                    IEnumerable<DocumentFormat.OpenXml.OpenXmlElement> texts = new DocumentFormat.OpenXml.OpenXmlElement?[] { body, package.MainDocumentPart!.FootnotesPart?.Footnotes }
                        .OfType<DocumentFormat.OpenXml.OpenXmlElement>();
                    string wordText = string.Join(" ", texts.SelectMany(static part => part.Descendants<DocumentFormat.OpenXml.Wordprocessing.Paragraph>())
                        .Select(static paragraph => string.Concat(paragraph.Descendants<DocumentFormat.OpenXml.Wordprocessing.Text>().Select(static text => text.Text))));
                    AssertTokenRecall(sourceTokens, wordText, routeConfiguration.GetProperty("minimumTokenRecall").GetDouble(), route);
                    if (expectedTables) Assert.NotEmpty(body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Table>());
                }
                return;
            case "pdf-to-html":
                string html = logical.ToHtml(new PdfHtmlExportOptions { Profile = PdfHtmlProfile.Semantic });
                Assert.Contains("<!doctype html", html, StringComparison.OrdinalIgnoreCase);
                Assert.Equal(logical.Pages.Count, Regex.Matches(html, "class=\"pdf-page\"[^>]*data-page-number=", RegexOptions.CultureInvariant).Count);
                AssertTokenRecall(sourceTokens, System.Net.WebUtility.HtmlDecode(Regex.Replace(html, "<[^>]+>", " ")), routeConfiguration.GetProperty("minimumTokenRecall").GetDouble(), route);
                return;
            case "pdf-to-xlsx":
                using (var stream = new MemoryStream()) {
                    var conversion = logical.ConvertToExcelWithEvidence();
        using var convertedWorkbook = conversion.Value;
        convertedWorkbook.Save(stream);
        PdfExcelTableImportReport report = conversion.Report;
                    byte[] workbook = stream.ToArray();
                    if (expectedTables) Assert.NotEmpty(report.Entries);
                    HashSet<string>? tableTokens = null;
                    if (report.Entries.Count > 0) {
                        tableTokens = GetTokens(string.Join(" ", logical.Tables.SelectMany(static table => {
                            PdfCore.PdfLogicalTableData data = PdfCore.PdfLogicalTableAnalysis.Extract(table);
                            return data.Columns.Concat(data.Rows.SelectMany(static row => row));
                        })));
                    } else {
                        Assert.True(report.HasOmittedPageContent, "A table-only XLSX projection must report omitted non-table page content.");
                    }
                    using SpreadsheetDocument package = SpreadsheetDocument.Open(new MemoryStream(workbook), false);
                    Assert.NotNull(package.WorkbookPart?.Workbook);
                    if (report.Entries.Count > 0) {
                        // Tables with merged cells or several header rows are plain cells.
                        Assert.Equal(report.Entries.Count(static entry => entry.TableName.Length > 0),
                            package.WorkbookPart!.WorksheetParts.Sum(static worksheet => worksheet.TableDefinitionParts.Count()));
                        AssertTokenRecall(tableTokens!, GetSpreadsheetText(package), routeConfiguration.GetProperty("minimumTableTokenRecall").GetDouble(), route);
                    }
                }
                return;
            case "pdf-to-pptx":
                PdfPowerPointConversionResult result = PdfCore.PdfDocument.Load(new System.IO.MemoryStream(source))
                    .ConvertToPowerPointWithEvidence(PdfPowerPointExportOptions.CreateEditableContent());
                using (result.Value) {
                    using var stream = new MemoryStream();
                    result.Value.Save(stream);
                    using PresentationDocument package = PresentationDocument.Open(new MemoryStream(stream.ToArray()), false);
                    Assert.Equal(logical.Pages.Count, package.PresentationPart!.SlideParts.Count());
                    string presentationText = string.Join(" ", package.PresentationPart.SlideParts.SelectMany(static slide => slide.Slide!.Descendants<A.Text>()).Select(static text => text.Text));
                    AssertTokenRecall(sourceTokens, presentationText, routeConfiguration.GetProperty("minimumTokenRecall").GetDouble(), route);
                    if (expectedTables) Assert.NotEmpty(package.PresentationPart.SlideParts.SelectMany(static slide => slide.Slide!.Descendants<A.Table>()));
                }
                return;
            case "pdf-to-odt": {
                PdfOdtConversionResult odtResult = logical.ConvertToOdtWithEvidence(null, default);
                byte[] artifact = odtResult.Value.ToBytes();
                OdtDocument reopened = OdtDocument.Load(new MemoryStream(artifact));
                Assert.NotEmpty(reopened.Paragraphs);
                IEnumerable<OdtParagraph> odtTexts = reopened.Paragraphs.Concat(reopened.Paragraphs.SelectMany(static paragraph => paragraph.Notes).SelectMany(static note => note.Paragraphs));
                AssertTokenRecall(sourceTokens, string.Join(" ", odtTexts.Select(static paragraph => paragraph.Text)), routeConfiguration.GetProperty("minimumTokenRecall").GetDouble(), route);
                return;
            }
            case "pdf-to-ods": {
                PdfOdsConversionResult odsResult = logical.ConvertToOdsWithEvidence(null, default);
                byte[] artifact = odsResult.Value.ToBytes();
                OdsDocument reopened = OdsDocument.Load(new MemoryStream(artifact));
                Assert.NotEmpty(reopened.Sheets);
                if (expectedTables) {
                    HashSet<string> tableTokens = GetTokens(string.Join(" ", logical.Tables.SelectMany(static table => {
                        PdfCore.PdfLogicalTableData data = PdfCore.PdfLogicalTableAnalysis.Extract(table);
                        return data.Columns.Concat(data.Rows.SelectMany(static row => row));
                    })));
                    AssertTokenRecall(tableTokens, ReadOpenDocumentText(artifact), routeConfiguration.GetProperty("minimumTableTokenRecall").GetDouble(), route);
                } else {
                    Assert.True(odsResult.Report.PdfReport.HasOmittedPageContent, "A table-only ODS projection must report omitted non-table page content.");
                }
                return;
            }
            case "pdf-to-odp": {
                PdfOdpConversionResult odpResult = logical.ConvertToOdpWithEvidence(new PdfOdpExportOptions { PdfPowerPointOptions = PdfPowerPointExportOptions.CreateEditableContent() }, default);
                byte[] artifact = odpResult.Value.ToBytes();
                OdpDocument reopened = OdpDocument.Load(new MemoryStream(artifact));
                Assert.Equal(logical.Pages.Count, reopened.Slides.Count);
                AssertTokenRecall(sourceTokens, ReadOpenDocumentText(artifact), routeConfiguration.GetProperty("minimumTokenRecall").GetDouble(), route);
                return;
            }
            case "pdf-to-png": {
                var options = new PdfCore.PdfImageExportOptions {
                    Format = global::OfficeIMO.OfficeImageExportFormat.Png,
                    Scale = routeConfiguration.GetProperty("dpi").GetDouble() / 96D,
                    ContinueOnError = false
                };
                IReadOnlyList<PdfCore.PdfPageRenderResult> first = PdfCore.PdfPageImageRenderer.RenderPages(source, options: options);
                IReadOnlyList<PdfCore.PdfPageRenderResult> second = PdfCore.PdfPageImageRenderer.RenderPages(source, options: options);
                Assert.Equal(logical.Pages.Count, first.Count);
                Assert.Equal(first.Count, second.Count);
                for (int index = 0; index < first.Count; index++) {
                    Assert.True(first[index].Succeeded);
                    Assert.True(first[index].Width > 0 && first[index].Height > 0);
                    AssertPng(first[index].Bytes!);
                    Assert.Equal(first[index].Bytes, second[index].Bytes);
                }
                return;
            }
            default:
                throw new InvalidOperationException("Unknown reverse-conversion route: " + route);
        }
    }

    private static HashSet<string> GetTokens(string value) => Regex.Matches(value.ToLowerInvariant(), @"[\p{L}\p{N}]{4,}", RegexOptions.CultureInvariant)
        .Cast<Match>()
        .Select(static match => match.Value)
        .ToHashSet(StringComparer.Ordinal);

    private static void AssertTokenRecall(HashSet<string> expectedTokens, string actualText, double minimumRecall, string route) {
        Assert.NotEmpty(expectedTokens);
        HashSet<string> actualTokens = GetTokens(actualText);
        int retained = expectedTokens.Count(actualTokens.Contains);
        double recall = (double)retained / expectedTokens.Count;
        Assert.True(recall >= minimumRecall, route + " retained " + retained + "/" + expectedTokens.Count + " source tokens (" + recall.ToString("P1", System.Globalization.CultureInfo.InvariantCulture) + "); expected at least " + minimumRecall.ToString("P1", System.Globalization.CultureInfo.InvariantCulture) + ". Missing: " + string.Join(", ", expectedTokens.Except(actualTokens).OrderBy(static token => token, StringComparer.Ordinal)));
    }

    private static string GetSpreadsheetText(SpreadsheetDocument package) {
        string[] sharedStrings = package.WorkbookPart?.SharedStringTablePart?.SharedStringTable?
            .Elements<S.SharedStringItem>()
            .Select(static item => item.InnerText)
            .ToArray() ?? Array.Empty<string>();
        var values = new List<string>();
        foreach (S.Cell cell in package.WorkbookPart!.WorksheetParts.SelectMany(static worksheet => worksheet.Worksheet!.Descendants<S.Cell>())) {
            if (cell.DataType?.Value == S.CellValues.SharedString &&
                int.TryParse(cell.CellValue?.Text, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int sharedIndex) &&
                sharedIndex >= 0 && sharedIndex < sharedStrings.Length) {
                values.Add(sharedStrings[sharedIndex]);
            } else if (cell.InlineString is not null) {
                values.Add(cell.InlineString.InnerText);
            } else if (cell.CellValue is not null) {
                values.Add(cell.CellValue.Text);
            }
        }
        return string.Join(" ", values);
    }

    private static string ReadOpenDocumentText(byte[] artifact) {
        using var archive = new ZipArchive(new MemoryStream(artifact), ZipArchiveMode.Read, leaveOpen: false);
        ZipArchiveEntry content = archive.GetEntry("content.xml") ?? throw new InvalidDataException("OpenDocument package did not contain content.xml.");
        using StreamReader reader = new StreamReader(content.Open());
        return Regex.Replace(reader.ReadToEnd(), "<[^>]+>", " ");
    }

    private static void AssertPng(byte[] artifact) {
        Assert.True(artifact.Length > 24);
        Assert.Equal(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 }, artifact.Take(8).ToArray());
        Assert.Equal("IHDR", System.Text.Encoding.ASCII.GetString(artifact, 12, 4));
    }

    private static OcrTextSpan OcrAt(
        OcrRequest request,
        string text,
        double x,
        double y,
        double width,
        double height) =>
        new OcrTextSpan {
            Level = OcrTextSpanLevel.Word,
            Text = text,
            Confidence = 0.98D,
            CoordinateUnit = OcrCoordinateUnit.Points,
            Region = new OcrRegion { X = x, Y = y, Width = width, Height = height }
        };

    private static OcrResult Result(IEnumerable<OcrTextSpan> spans) => new OcrResult { Spans = spans.ToArray() };

    private static byte[] WithUserUnit(byte[] source, double userUnit) =>
        PdfCore.PdfDocumentObjectGraphRewriter.Rewrite(source, null, null, (objects, security) => {
            PdfCore.PdfIndirectObject page = Assert.Single(objects.Values, static item =>
                item.Value is PdfCore.PdfDictionary dictionary &&
                string.Equals(dictionary.Get<PdfCore.PdfName>("Type")?.Name, "Page", StringComparison.Ordinal));
            Assert.IsType<PdfCore.PdfDictionary>(page.Value).Items["UserUnit"] = new PdfCore.PdfNumber(userUnit);
            return security.InfoObjectNumber;
        });

    private sealed class ScorecardOcrProvider : IOcrEngine {
        private readonly Func<OcrRequest, OcrResult> _response;
        internal ScorecardOcrProvider(Func<OcrRequest, OcrResult> response) { _response = response; }
        public string Id => "scorecard-fixture";
        public OcrEngineCapabilities Capabilities { get; } = new OcrEngineCapabilities {
            SupportedMediaTypes = new[] { "image/png" },
            SupportsWordSpans = true,
            SupportsConfidence = true
        };
        public System.Threading.Tasks.Task<OcrResult> RecognizeAsync(
            OcrRequest request,
            System.Threading.CancellationToken cancellationToken = default) {
            cancellationToken.ThrowIfCancellationRequested();
            return System.Threading.Tasks.Task.FromResult(_response(request));
        }
    }

    private static string FindRepositoryRoot() =>
        RepositoryTestPaths.Find();
}
