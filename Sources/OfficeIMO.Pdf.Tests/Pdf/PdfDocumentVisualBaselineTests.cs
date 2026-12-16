using System.Globalization;
using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDocumentVisualBaselineTests {
    [Fact]
    public void RepresentativeReport_MatchesVisualGeometryBaseline() {
        var options = new PdfCreateOptions {
            BackgroundColor = null,
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10.5),
            // Fixed snapshots keep their measured body rhythm as creation themes evolve.
            DefaultParagraphStyle = new PdfParagraphStyle {
                LineHeight = 1.4D,
                SpacingAfter = OfficeLength.Points(10.5D * 1.4D * 0.3D)
            },
            PageSetup = {
                Footer = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(8), Format = "OfficeIMO.Pdf visual gate - page {page}/{pages}", Alignment = OfficeAlignment.Right, Show = true }
            }
        };

        byte[] bytes = PdfDocument.Create(options)
            .WithInfo(title: "OfficeIMO.Pdf Visual Baseline", author: "OfficeIMO")
            .H1("OfficeIMO.Pdf Visual Baseline", OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(32, 76, 120))
            .Paragraph(p => {
                p.AddText("This report combines ");
                p.AddText("rich text").Bold();
                p.AddText(", proportional Helvetica spacing, wrapped table cells, lists, panels, and footer text.");
            })
            .PanelParagraph(
                p => p.AddText("Panel content should sit inside the page margins with comfortable padding and without clipping."),
                new PdfPanelStyle {
                    Background = global::OfficeIMO.OfficeColor.FromRgb(245, 248, 252),
                    BorderColor = global::OfficeIMO.OfficeColor.FromRgb(150, 170, 190),
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(7))})
            .Bullets(new[] {
                "Readable line spacing",
                "Stable text geometry",
                "No right-edge overflow"
            })
            .Table(new[] {
                new[] { "Area", "Expectation", "Status" },
                new[] { "Typography", "Natural word spacing for standard proportional fonts.", "Guarded" },
                new[] { "Tables", "Long content wraps inside cells instead of drawing through adjacent columns or page margins.", "Guarded" },
                new[] { "PowerShell", "PSWriteOffice can eventually expose this engine as the PSWritePDF successor.", "Roadmap" }
            }, style: PdfTableStyles.RightAlignedNumbers())
            .Paragraph(p => p.AddText("End of visual baseline."), OfficeAlignment.Right, global::OfficeIMO.OfficeColor.FromRgb(80, 80, 80))
            .ToBytes();

        PdfDocumentRasterVisualBaselineTests.WriteReviewPdfArtifact("representative-report-snapshot", bytes);
        string snapshot = BuildVisualSnapshot(bytes, options.PageSetup.Margins.Right.ToPoints());
        PdfDocumentRasterVisualBaselineTests.WriteReviewPdfArtifact("representative-geometry", bytes);
        AssertVisualBaseline("officeimo-pdf-representative-report", snapshot);
    }

    [Fact]
    public void ProfessionalReport_MatchesVisualContentBaseline() {
        var options = new PdfCreateOptions {
            BackgroundColor = null,
            DefaultFont = PdfStandardFont.Helvetica,
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(10),
            // Fixed snapshots keep their measured body rhythm as creation themes evolve.
            DefaultParagraphStyle = new PdfParagraphStyle {
                LineHeight = 1.4D,
                SpacingAfter = OfficeLength.Points(10D * 1.4D * 0.3D)
            },
            PageSetup = {
                Header = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(8), Format = "OfficeIMO.Pdf professional report", Alignment = OfficeAlignment.Left, Offset = global::OfficeIMO.OfficeLength.Points(18), Show = true },
                Footer = { StandardFont = PdfStandardFont.Helvetica, FontSize = global::OfficeIMO.OfficeLength.Points(8), Format = "OfficeIMO.Pdf professional report - page {page}/{pages}", Alignment = OfficeAlignment.Center, Show = true }
            },
            CreateOutlineFromHeadings = true
        };

        byte[] logo = PdfPngTestImages.CreateRgbPng(200, 100);
        byte[] alphaBadge = CreateTransparentBadgePng();

        byte[] bytes = PdfDocument.Create(options)
            .WithInfo(title: "OfficeIMO.Pdf Professional Report", author: "OfficeIMO")
            .H1("Executive Security Summary", OfficeAlignment.Left, global::OfficeIMO.OfficeColor.FromRgb(25, 55, 85))
            .Paragraph(p => {
                p.AddText("A polished first-party PDF report built with ");
                p.AddText("OfficeIMO.Pdf").Bold();
                p.AddText(", shared drawing descriptors, wrapped tables, images, and generated bookmarks.");
            })
            .Image(logo, 120, 60, OfficeAlignment.Right, fit: OfficeImageFit.Contain)
            .PanelParagraph(
                p => { p.AddText("Healthy").Bold(); p.AddText(" posture with no critical findings."); },
                CreateStatusPanelStyle(),
                color: global::OfficeIMO.OfficeColor.FromRgb(42, 132, 82))
            .Image(alphaBadge, 18, 18, OfficeAlignment.Left)
            .Shape(CreateAccentRibbon(), spacingBefore: 12, spacingAfter: 10)
            .PanelParagraph(
                p => p.AddText("Operator note: long values should wrap cleanly, tables should stay inside the page, and reusable drawing primitives should remain available to Word, Excel, PowerPoint, and PDF exporters."),
                new PdfPanelStyle {
                    Background = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
                    BorderColor = global::OfficeIMO.OfficeColor.FromRgb(183, 194, 207),
                    Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7), global::OfficeIMO.OfficeLength.Points(9), global::OfficeIMO.OfficeLength.Points(7))})
            .Table(new[] {
                new[] { "Signal", "Evidence", "Action" },
                new[] { "DMARC", "Policy is enforced for the primary domain and aligned subdomains.", "Monitor" },
                new[] { "TLS", "Certificate chain and protocol posture are ready for automated PSWriteOffice reports.", "Keep" },
                new[] { "DNS", "Delegation and stale-record checks are summarized without overflowing table cells.", "Review" },
                new[] { "PDF", "The report is generated by the MIT licensed dependency-free OfficeIMO.Pdf engine.", "Expand" }
            }, style: CreateReportTableStyle())
            .Image(logo, 112, 36, OfficeAlignment.Center, fit: OfficeImageFit.Contain)
            .Paragraph(p => p.AddText("Generated by OfficeIMO.Pdf."), OfficeAlignment.Right, global::OfficeIMO.OfficeColor.FromRgb(80, 80, 80))
            .ToBytes();

        PdfDocumentRasterVisualBaselineTests.WriteReviewPdfArtifact("professional-report-snapshot", bytes);
        string snapshot = BuildVisualSnapshot(bytes, options.PageSetup.Margins.Right.ToPoints());
        PdfDocumentRasterVisualBaselineTests.WriteReviewPdfArtifact("professional-content", bytes);
        AssertVisualBaseline("officeimo-pdf-professional-report", snapshot);
    }

    private static string BuildVisualSnapshot(byte[] pdfBytes, double marginRight) {
        using var pdf = PdfPigDocument.Open(new MemoryStream(pdfBytes));
        var sb = new StringBuilder();
        sb.AppendLine("pages=" + pdf.NumberOfPages.ToString(CultureInfo.InvariantCulture));

        for (int pageNumber = 1; pageNumber <= pdf.NumberOfPages; pageNumber++) {
            var page = pdf.GetPage(pageNumber);
            var visibleLetters = page.Letters
                .Where(static letter => !string.IsNullOrEmpty(letter.Value) && !char.IsWhiteSpace(letter.Value[0]))
                .ToList();

            double minX = visibleLetters.Count == 0 ? 0 : visibleLetters.Min(static letter => letter.StartBaseLine.X);
            double maxX = visibleLetters.Count == 0 ? 0 : visibleLetters.Max(static letter => letter.EndBaseLine.X);
            double minY = visibleLetters.Count == 0 ? 0 : visibleLetters.Min(static letter => letter.StartBaseLine.Y);
            double maxY = visibleLetters.Count == 0 ? 0 : visibleLetters.Max(static letter => letter.StartBaseLine.Y);

            sb.AppendLine("[page:" + pageNumber.ToString(CultureInfo.InvariantCulture) + "]");
            sb.AppendLine("size=" + Format(page.Width) + "x" + Format(page.Height));
            sb.AppendLine("visibleLetters=" + visibleLetters.Count.ToString(CultureInfo.InvariantCulture));
            sb.AppendLine("bounds=x:" + Format(minX) + ".." + Format(maxX) + " y:" + Format(minY) + ".." + Format(maxY));
            sb.AppendLine("rightOverflow=" + Format(Math.Max(0, maxX - (page.Width - marginRight))));

            var lines = page.Letters
                .Where(static letter => !string.IsNullOrEmpty(letter.Value))
                .GroupBy(static letter => Math.Round(letter.StartBaseLine.Y, 1))
                .OrderByDescending(static group => group.Key)
                .Select(static group => {
                    var ordered = group.OrderBy(static letter => letter.StartBaseLine.X).ToList();
                    string text = string.Concat(ordered.Select(static letter => letter.Value)).Trim();
                    double x1 = ordered.Min(static letter => letter.StartBaseLine.X);
                    double x2 = ordered.Max(static letter => letter.EndBaseLine.X);
                    double pointSize = ordered
                        .Where(static letter => !string.IsNullOrWhiteSpace(letter.Value))
                        .Select(static letter => letter.PointSize)
                        .DefaultIfEmpty(0)
                        .Max();

                    return new VisualLine(group.Key, x1, x2, pointSize, NormalizeLineText(text));
                })
                .Where(static line => line.Text.Length > 0)
                .ToList();

            sb.AppendLine("lines=" + lines.Count.ToString(CultureInfo.InvariantCulture));
            for (int i = 0; i < lines.Count; i++) {
                var line = lines[i];
                sb.AppendLine(
                    "line[" + i.ToString(CultureInfo.InvariantCulture) + "]=" +
                    "y:" + Format(line.Y) +
                    " x:" + Format(line.X1) +
                    " w:" + Format(line.X2 - line.X1) +
                    " size:" + Format(line.PointSize) +
                    " text:" + line.Text);
            }
        }

        AppendContentStreamSignals(sb, pdfBytes);

        return sb.ToString().TrimEnd();
    }

    private static void AppendContentStreamSignals(StringBuilder sb, byte[] pdfBytes) {
        string pdfText = Encoding.ASCII.GetString(pdfBytes);
        string content = ExtractNonImageStreams(pdfBytes);
        int imageDraws = CountOccurrences(content, " Do");
        int imageSoftMasks = CountOccurrences(pdfText, "/SMask");
        int visibleImageXObjects = Math.Max(imageDraws, CountOccurrences(pdfText, "/Subtype /Image") - imageSoftMasks);

        sb.AppendLine("[content-streams]");
        sb.AppendLine("imageXObjects=" + visibleImageXObjects.ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("imageSoftMasks=" + imageSoftMasks.ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("imageDraws=" + imageDraws.ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("clipOps=" + CountOccurrences(content, " W n").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("graphicsStateResources=" + CountOccurrences(pdfText, "/Type /ExtGState").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("graphicsStateUses=" + CountOccurrences(content, " gs").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("shadingResources=" + CountOccurrences(pdfText, "/ShadingType 2").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("shadingDraws=" + CountOccurrences(content, " sh").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("rectOps=" + CountOccurrences(content, " re").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("curveOps=" + CountOccurrences(content, " c").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("saveOps=" + CountOperatorLines(content, "q").ToString(CultureInfo.InvariantCulture));
        sb.AppendLine("restoreOps=" + CountOperatorLines(content, "Q").ToString(CultureInfo.InvariantCulture));

        var visualOps = content
            .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(NormalizeContentLine)
            .Where(static line => line.Contains("/Im") || line.Contains(" W n") || line.Contains(" sh") || line.Contains(" gs"))
            .Take(20)
            .ToList();

        sb.AppendLine("visualOps=" + visualOps.Count.ToString(CultureInfo.InvariantCulture));
        for (int i = 0; i < visualOps.Count; i++) {
            sb.AppendLine("visualOp[" + i.ToString(CultureInfo.InvariantCulture) + "]=" + visualOps[i]);
        }
    }

    private static string ExtractNonImageStreams(byte[] pdf) {
        var (objects, _) = PdfSyntax.ParseObjects(pdf);
        var builder = new StringBuilder();
        foreach (PdfStream stream in objects.Values.Select(value => value.Value).OfType<PdfStream>()) {
            if (stream.Dictionary.Get<PdfName>("Subtype")?.Name == "Image") continue;
            builder.AppendLine(PdfEncoding.Latin1GetString(OfficeIMO.Pdf.Filters.StreamDecoder.Decode(
                stream.Dictionary, stream.Data, objects)));
        }
        return builder.ToString();
    }

    private static int CountOccurrences(string text, string value) {
        int count = 0;
        int index = 0;
        while ((index = text.IndexOf(value, index, StringComparison.Ordinal)) >= 0) {
            count++;
            index += value.Length;
        }

        return count;
    }

    private static int CountOperatorLines(string content, string operatorName) =>
        content
            .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(static line => line.Trim())
            .Count(line => string.Equals(line, operatorName, StringComparison.Ordinal));

    private static string NormalizeContentLine(string line) {
        var sb = new StringBuilder(line.Length);
        bool previousWhitespace = false;
        foreach (char ch in line.Trim()) {
            if (char.IsWhiteSpace(ch)) {
                if (!previousWhitespace) sb.Append(' ');
                previousWhitespace = true;
                continue;
            }

            sb.Append(ch);
            previousWhitespace = false;
        }

        string normalized = NormalizeImageResourceNames(sb.ToString());
        return normalized.Length <= 160 ? normalized : normalized.Substring(0, 160);
    }

    private static string NormalizeImageResourceNames(string line) {
        var sb = new StringBuilder(line.Length);
        for (int i = 0; i < line.Length; i++) {
            if (i + 3 < line.Length &&
                line[i] == '/' &&
                line[i + 1] == 'I' &&
                line[i + 2] == 'm' &&
                char.IsDigit(line[i + 3])) {
                sb.Append("/Im#");
                i += 3;
                while (i + 1 < line.Length && char.IsDigit(line[i + 1])) {
                    i++;
                }

                continue;
            }

            sb.Append(line[i]);
        }

        return sb.ToString();
    }

    private static void AssertVisualBaseline(string name, string actualSnapshot) {
        string expectedPath = GetExpectedPath(name);
        if (string.Equals(Environment.GetEnvironmentVariable("OFFICEIMO_UPDATE_PDF_VISUAL_BASELINE"), "1", StringComparison.Ordinal)) {
            Directory.CreateDirectory(Path.GetDirectoryName(expectedPath)!);
            File.WriteAllText(expectedPath, actualSnapshot + Environment.NewLine, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            return;
        }

        if (!File.Exists(expectedPath)) {
            throw new FileNotFoundException(
                "PDF visual baseline missing. Set OFFICEIMO_UPDATE_PDF_VISUAL_BASELINE=1 and re-run this test to generate it.",
                expectedPath);
        }

        string expected = File.ReadAllText(expectedPath, Encoding.UTF8)
            .Replace("\r\n", "\n")
            .TrimEnd();
        string actual = actualSnapshot
            .Replace("\r\n", "\n")
            .TrimEnd();

        Assert.Equal(expected, actual);
    }

    private static string GetExpectedPath(string fixtureName) =>
        Path.Combine(GetTestsProjectRoot(), "Pdf", "VisualBaselines", fixtureName + ".snapshot.txt");

    private static string GetTestsProjectRoot() =>
        Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.Pdf.Tests");

    private static string Format(double value) =>
        Math.Round(value, 1, MidpointRounding.AwayFromZero).ToString("0.0", CultureInfo.InvariantCulture);

    private static string NormalizeLineText(string text) {
        var sb = new StringBuilder(text.Length);
        bool previousWhitespace = false;
        foreach (char ch in text) {
            if (char.IsWhiteSpace(ch)) {
                if (!previousWhitespace) sb.Append(' ');
                previousWhitespace = true;
                continue;
            }

            sb.Append(ch);
            previousWhitespace = false;
        }

        string normalized = sb.ToString().Trim();
        return normalized.Length <= 120 ? normalized : normalized.Substring(0, 120);
    }

    private static PdfPanelStyle CreateStatusPanelStyle() {
        return new PdfPanelStyle {
            Background = global::OfficeIMO.OfficeColor.FromRgb(230, 247, 238),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(42, 132, 82),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(1.2),
            Padding = new global::OfficeIMO.OfficeInsets(global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(5), global::OfficeIMO.OfficeLength.Points(8), global::OfficeIMO.OfficeLength.Points(5)),
            MaxWidth = global::OfficeIMO.OfficeLength.Points(245)
        };
    }

    private static OfficeShape CreateAccentRibbon() {
        var accent = OfficeShape.RoundedRectangle(168, 8, 4);
        accent.FillGradient = OfficeLinearGradient.Horizontal(
            OfficeColor.FromRgb(32, 76, 120),
            OfficeColor.FromRgb(78, 159, 188));
        accent.Shadow = new OfficeShadow(OfficeColor.Black, 0.16, 1.5, 1.5);
        accent.StrokeColor = OfficeColor.FromRgb(32, 76, 120);
        accent.StrokeWidth = 0;
        return accent;
    }

    private static PdfTableStyle CreateReportTableStyle() {
        return new PdfTableStyle {
            HeaderFill = global::OfficeIMO.OfficeColor.FromRgb(32, 76, 120),
            HeaderTextColor = global::OfficeIMO.OfficeColor.White,
            TextColor = global::OfficeIMO.OfficeColor.FromRgb(31, 41, 55),
            BandedRowFill = global::OfficeIMO.OfficeColor.FromRgb(248, 250, 252),
            BorderColor = global::OfficeIMO.OfficeColor.FromRgb(210, 218, 226),
            BorderWidth = global::OfficeIMO.OfficeLength.Points(0.5),
            CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(6), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(6),
            CellPaddingTop = global::OfficeIMO.OfficeLength.Points(5), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(5),
            AutoFitColumns = true
        };
    }

    private static byte[] CreateTransparentBadgePng() => PdfPngTestImages.CreateRgbaPng(0x2A, 0x84, 0x52, 0xA0);

    private readonly struct VisualLine {
        internal VisualLine(double y, double x1, double x2, double pointSize, string text) {
            Y = y;
            X1 = x1;
            X2 = x2;
            PointSize = pointSize;
            Text = text;
        }

        internal double Y { get; }
        internal double X1 { get; }
        internal double X2 { get; }
        internal double PointSize { get; }
        internal string Text { get; }
    }
}
