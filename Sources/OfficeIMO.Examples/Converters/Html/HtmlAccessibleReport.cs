using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Html;

internal static partial class Html {
    /// <summary>Renders a tagged report using the same embedded fonts for layout and PDF text.</summary>
    /// <remarks>The conversion checks the PDF's accessibility and refuses it when the check reports an error.</remarks>
    public static PdfDocument CreateAccessibleReport(string html, byte[] regularFont,
        byte[] boldFont, PdfComplianceProfile profile = PdfComplianceProfile.PdfUa1) {
        var options = new HtmlPdfExportOptions {
            Profile = HtmlRenderIntentProfile.PrintPaged,
            CheckAccessibility = true,
            LossPolicy = OfficeLossPolicy.Fail,
            DefaultFontFamily = "Helvetica",
            PdfOptions = new PdfCreateOptions().PdfUa(profile, "en")
                .EmbedStandardFont(PdfStandardFont.Helvetica, regularFont, "Carlito")
                .EmbedStandardFont(PdfStandardFont.HelveticaBold, boldFont, "Carlito Bold")
        };
        options.PdfOptions.ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic();
        options.Fonts.Add("Helvetica", regularFont).Add("Helvetica", boldFont, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
        return HtmlConversionDocument.Parse(html).ToPdf(options);
    }

    public static void Example_HtmlAccessibleReport(string folderPath, bool openPdf) {
        string html = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Converters", "Html", "Content", "Reports", "accessibility-review.html"));
        byte[] regular = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Assets", "Fonts", "Carlito-Regular.ttf"));
        byte[] bold = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Assets", "Fonts", "Carlito-Bold.ttf"));
        foreach (PdfComplianceProfile profile in new[] { PdfComplianceProfile.PdfUa1, PdfComplianceProfile.PdfUa2 }) {
            using PdfDocument pdf = CreateAccessibleReport(html, regular, bold, profile);
            string path = Path.Combine(folderPath, "HtmlAccessibleReport-" + profile + ".pdf");
            File.WriteAllBytes(path, pdf.ToBytes());
            Console.WriteLine("Created " + path + "; validate these exact bytes independently and complete the reading review.");
            if (openPdf)
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(path) { UseShellExecute = true });
        }
    }
}
