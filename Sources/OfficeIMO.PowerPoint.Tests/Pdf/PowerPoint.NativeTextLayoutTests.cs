using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointNativeTextLayoutTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativePdfAndSnapshotAgreeOnWrappedAndSpacedTextBaselinesAndRetainLinks(bool managedShaping) {
        var fonts = new OfficeFontFaceCollection().Add("NativeFixture",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont());
        var profile = new OfficeRenderingProfile("native-text-regression", fonts, managedShaping ? OfficeManagedTextShapingProvider.Instance : null);
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        presentation.ClearThemeTextDefaults();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(440),OfficeIMO.OfficeLength.Points(260));
        PowerPointSlide slide = presentation.AddSlide();
        PowerPointTextBox plain = slide.AddTextBox("PLAIN baseline",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(15),global::OfficeIMO.OfficeLength.Points(175),global::OfficeIMO.OfficeLength.Points(44));
        plain.FontFamily = "NativeFixture";
        plain.FontSize = global::OfficeIMO.OfficeLength.Points(13);

        PowerPointTextBox wrapped = slide.AddTextBox("ALPHA",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(68),global::OfficeIMO.OfficeLength.Points(175),global::OfficeIMO.OfficeLength.Points(90));
        wrapped.FontFamily = "NativeFixture";
        wrapped.FontSize = global::OfficeIMO.OfficeLength.Points(13);
        PowerPointTextRun italic = wrapped.Paragraphs[0].AddText(" beta gamma delta epsilon zeta eta theta");
        italic.Italic = true;
        italic.FontSize = global::OfficeIMO.OfficeLength.Points(13);
        italic.FontFamily = "NativeFixture";

        PowerPointTextBox linked = slide.AddTextBox("LINKONE LINKTWO LINKTHREE ",global::OfficeIMO.OfficeLength.Points(230),global::OfficeIMO.OfficeLength.Points(15),global::OfficeIMO.OfficeLength.Points(160),global::OfficeIMO.OfficeLength.Points(90));
        linked.FontFamily = "NativeFixture";
        linked.FontSize = global::OfficeIMO.OfficeLength.Points(13);
        linked.Paragraphs[0].Runs[0].Hyperlink("https://officeimo.net/native-layout");
        linked.TextVerticalAlignment = OfficeTextVerticalAlignment.Center;
        linked.Paragraphs[0].Alignment = OfficeAlignment.Center;
        PowerPointTextRun tail = linked.Paragraphs[0].AddText("TAIL");
        tail.Bold = true;
        tail.FontFamily = "NativeFixture";

        PowerPointTextBox spaced = slide.AddTextBox("FIRST",global::OfficeIMO.OfficeLength.Points(20),global::OfficeIMO.OfficeLength.Points(175),global::OfficeIMO.OfficeLength.Points(375),global::OfficeIMO.OfficeLength.Points(75));
        spaced.FontFamily = "NativeFixture";
        spaced.FontSize = global::OfficeIMO.OfficeLength.Points(13);
        spaced.Paragraphs[0].Runs[0].Underline = true;
        spaced.Paragraphs[0].SpacingAfter(global::OfficeIMO.OfficeLength.Points(9));
        PowerPointParagraph second = spaced.AddParagraph("SECOND");
        second.Runs[0].Underline = true;
        second.Runs[0].FontFamily = "NativeFixture";
        second.Alignment = OfficeAlignment.Right;

        var images = new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg };
        images.RenderingProfile(profile);
        byte[] svg = slide.ToImage(images).Bytes;
        PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot(images);
        Assert.Contains(snapshot.TextSpans, span => span.Text == "ALPHA" && span.BaseFont == "NativeFixture"
            && span.FontSize == 13D && !span.Italic);
        Assert.Contains(snapshot.TextSpans, span => span.Text.IndexOf("beta", StringComparison.Ordinal) >= 0
            && span.FontSize == 13D && span.Italic);
        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions().RenderingProfile(profile)).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = pdf.GetPage(1);
        var letters = page.Letters;
        string pdfText = string.Concat(letters.Select(letter => letter.Value));
        string snapshotText = string.Concat(snapshot.TextSpans.Select(span => span.Text));
        foreach (string marker in new[] { "PLAIN", "ALPHA", "LINKONE", "LINKTWO", "LINKTHREE", "TAIL", "FIRST", "SECOND" }) {
            Assert.Contains(marker, pdfText, StringComparison.Ordinal);
            Assert.Contains(marker, snapshotText, StringComparison.Ordinal);
        }
        var canonicalPage = PdfCore.PdfReadDocument.Open(bytes).Pages[0];
        // Compare the public PDF span geometry contract; another reader can use a different font-origin convention.
        Assert.Equal(canonicalPage.GetTextSpans().Select(span => (span.Text, Math.Round(span.X, 3), Math.Round(span.Y, 3), Math.Round(span.FontSize, 3), Math.Round(span.Advance, 3), Math.Round(span.RotationDegrees, 3))),
            snapshot.TextSpans.Select(span => (span.Text, Math.Round(span.X, 3), Math.Round(span.Y, 3), Math.Round(span.FontSize, 3), Math.Round(span.Advance, 3), Math.Round(span.RotationDegrees, 3))));
        Assert.Equal("svg", System.Xml.Linq.XDocument.Parse(System.Text.Encoding.UTF8.GetString(svg)).Root!.Name.LocalName);
        Assert.Equal(new[] { "https://officeimo.net/native-layout" }, PdfCore.PdfInspector.Inspect(bytes).LinkUris);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TextBoxInheritedFontsParticipateInPdfMeasurementPreflight(bool field) {
        const string inheritedFamily = "OfficeIMO Missing Inherited Text Face";
        var fonts = new OfficeFontFaceCollection().Add("NativeFixture",
            OfficeIMO.TestAssets.PdfTestFontAssets.LoadBundledOpenTypeCffFont());
        using var presentation = PowerPointDocument.Create(new MemoryStream());
        PowerPointTextBox box = presentation.AddSlide().AddTextBox("EXPLICIT",
            OfficeIMO.OfficeLength.Points(20), OfficeIMO.OfficeLength.Points(20),
            OfficeIMO.OfficeLength.Points(300), OfficeIMO.OfficeLength.Points(80));
        box.FontFamily = "NativeFixture";
        box.FontSize = OfficeIMO.OfficeLength.Points(13);
        PowerPointParagraph paragraph = box.Paragraphs[0];
        paragraph.SetFixtureParagraphProperties(new A.ParagraphProperties(
            new A.DefaultRunProperties(new A.LatinFont { Typeface = inheritedFamily }) { FontSize = 1800 }));
        if (field) {
            paragraph.AddField("slidenum", " beta gamma", "{44444444-4444-4444-4444-444444444444}").Italic = true;
        } else {
            paragraph.AddText(" beta gamma").Italic = true;
        }

        var options = new PowerPointPdfExportOptions {
            PdfOptions = { ResourcePolicy = PdfCore.PdfResourcePolicy.CreatePortableDeterministic() }
        }.RenderingProfile(new OfficeRenderingProfile("inherited-text-preflight", fonts));
        PdfCore.PdfDocumentConversionResult result = presentation.ConvertToPdfWithEvidence(options);

        // This warning is deterministic even when the host has no Office fonts installed.
        Assert.Contains(result.Warnings, warning => warning.Code == "font-family-substitution"
            && warning.Details.TryGetValue("fontFamily", out string? family) && family == inheritedFamily);
        OfficeRichTextRun[] runs = PowerPointPdfTextFormattingTests.GetDrawingTextRuns(
            Assert.IsType<PdfCore.PdfCanvasBlock>(Assert.Single(result.Value.Blocks))).ToArray();
        Assert.Contains(runs, run => run.Text == "EXPLICIT" && run.FontFamily == "NativeFixture"
            && run.FontSize.ToPoints() == 13D && !run.Italic);
        Assert.Contains(runs, run => run.Text == " beta gamma" && run.FontFamily == inheritedFamily
            && run.FontSize.ToPoints() == 18D && run.Italic);
    }
}
