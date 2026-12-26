using System.IO.Compression;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

public sealed class PowerPointSlideContentOmissionTests {
    [Fact]
    public void Pdf_reports_classic_and_modern_comments_as_omitted_per_slide() {
        var author = new PowerPointCommentAuthor("Reviewer", "RV");
        PdfCore.PdfDocumentConversionResult result = Convert((presentation, slide) => {
            slide.AddClassicComment("Classic note", author);
            slide.AddComment("Modern note", author);
        });

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == OfficeDiagnosticCodes.CommentsOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.Equal("Slide 1", warning.Source);
        Assert.StartsWith("2 ", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Pdf_reports_audio_and_video_clips_as_omitted() {
        PdfCore.PdfDocumentConversionResult result = Convert((_, slide) => {
            slide.AddVideo(new MemoryStream(new byte[] { 0, 0, 0, 24, 102, 116, 121, 112, 109, 112, 52, 50 }), "video/mp4", ".mp4");
            slide.AddAudio(new MemoryStream(new byte[] { 5, 8, 13, 21 }), "audio/wav", ".wav");
        });

        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == OfficeDiagnosticCodes.MediaOmitted);
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.StartsWith("2 ", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Pdf_draws_equations_as_text_and_reports_ink_as_omitted() {
        PdfCore.PdfDocumentConversionResult result = Convert((_, _) => { }, xml => xml.Replace("</p:spTree>",
            "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"80\" name=\"Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"254000\" y=\"2540000\"/><a:ext cx=\"3000000\" cy=\"500000\"/>" +
            "<a:chOff x=\"254000\" y=\"1270000\"/><a:chExt cx=\"3000000\" cy=\"500000\"/></a:xfrm></p:grpSpPr>" +
            EquationAlternateContent(81) + "</p:grpSp>" + EquationAlternateContent(90) +
            "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
            "<mc:Choice xmlns:p14=\"http://schemas.microsoft.com/office/powerpoint/2010/main\" Requires=\"p14\"><p14:contentPart/></mc:Choice></mc:AlternateContent></p:spTree>"));

        string text = PdfCore.PdfReadDocument.Open(result.ToBytes()).ExtractText();
        Assert.Equal(3, text.Split(new[] { "QQ=1" }, StringSplitOptions.None).Length);
        Assert.Equal(OfficeConversionLossKind.Approximation, Assert.Single(result.Warnings, item => item.Code == "equation-approximation").LossKind);
        PdfCore.PdfConversionWarning warning = Assert.Single(result.Warnings, item => item.Code == "unsupported-shape");
        Assert.Equal(OfficeConversionLossKind.Omission, warning.LossKind);
        Assert.StartsWith("1 ", warning.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Pdf_reports_no_slide_content_omissions_for_plain_text() {
        PdfCore.PdfDocumentConversionResult result = Convert((_, _) => { });

        Assert.DoesNotContain(result.Warnings, item => item.LossKind == OfficeConversionLossKind.Omission);
    }

    private static PdfCore.PdfDocumentConversionResult Convert(Action<PowerPointDocument, PowerPointSlide> build, Func<string, string>? rewriteSlide = null) {
        byte[] bytes;
        using (var stream = new MemoryStream())
        using (PowerPointDocument presentation = PowerPointDocument.Create(stream)) {
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Visible slide", OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(250), OfficeLength.Points(40));
            build(presentation, slide);
            bytes = presentation.ToBytes();
        }
        if (rewriteSlide != null) bytes = RewriteSlide(bytes, rewriteSlide);
        using PowerPointDocument loaded = PowerPointDocument.Load(new MemoryStream(bytes));
        return loaded.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions());
    }

    private static string EquationAlternateContent(int id) {
        string shape(string body) =>
            "<p:sp><p:nvSpPr><p:cNvPr id=\"" + id + "\" name=\"Equation\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr>" +
            "<p:spPr><a:xfrm><a:off x=\"254000\" y=\"1270000\"/><a:ext cx=\"3000000\" cy=\"500000\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr>" +
            "<p:txBody><a:bodyPr/><a:lstStyle/><a:p>" + body + "</a:p></p:txBody></p:sp>";
        return "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">" +
            "<mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\">" +
            shape("<a14:m><m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMath><m:r><m:t>QQ=1</m:t></m:r></m:oMath></m:oMathPara></a14:m>") +
            "</mc:Choice><mc:Fallback>" + shape("<a:r><a:t>QQ=1</a:t></a:r>") + "</mc:Fallback></mc:AlternateContent>";
    }

    private static byte[] RewriteSlide(byte[] package, Func<string, string> rewrite) {
        using var stream = new MemoryStream();
        stream.Write(package, 0, package.Length);
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.Entries.Single(item => item.FullName == "ppt/slides/slide1.xml");
            string text;
            using (var reader = new StreamReader(entry.Open())) text = reader.ReadToEnd();
            string rewritten = rewrite(text);
            Assert.NotEqual(text, rewritten);
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("ppt/slides/slide1.xml").Open(), new System.Text.UTF8Encoding(false));
            writer.Write(rewritten);
        }
        return stream.ToArray();
    }
}
