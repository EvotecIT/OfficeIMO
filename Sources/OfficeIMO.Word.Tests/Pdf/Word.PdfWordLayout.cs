using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Documents laid out as Word lays out the same markup. Expected positions come from Word's own PDF export of these
// constructs. This part builds and renders the documents; each other part holds one subject.
public sealed partial class WordPdfWordLayoutTests {
    private const string Namespaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
        "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
        "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"";

    private static double Baseline(PdfPigDocument pdf, string text) =>
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;

    private static PdfPigDocument Render(string body, string? header = null, string? footer = null, string? styles = null) =>
        PdfPigDocument.Open(RenderBytes(body, header, footer, styles));

    private static byte[] RenderBytes(string body, string? header = null, string? footer = null, string? styles = null) {
        using WordDocument document = Load(body, header, footer, styles);
        return document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    private static WordDocument Load(string body, string? header = null, string? footer = null, string? styles = null) {
        byte[] source;
        using (WordDocument document = WordDocument.Create()) {
            // The placeholder picture gives the package its image part.
            using var image = new MemoryStream(OfficeRasterImageEncoder.Encode(
                new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
            document.AddParagraph("PLACEHOLDER").AddImage(image, OfficeLength.Points(10D), OfficeLength.Points(10D), new WordImageOptions { FileName = "picture.png" });
            if (header != null || footer != null) {
                image.Position = 0;
                document.Sections[0].PageSetup.Header.AddParagraph("HEADER").AddImage(image, OfficeLength.Points(10D), OfficeLength.Points(10D), new WordImageOptions { FileName = "header.png" });
                image.Position = 0;
                document.Sections[0].PageSetup.Footer.AddParagraph("FOOTER").AddImage(image, OfficeLength.Points(10D), OfficeLength.Points(10D), new WordImageOptions { FileName = "footer.png" });
            }
            using var saved = new MemoryStream();
            document.Save(saved);
            source = saved.ToArray();
        }
        var package = new MemoryStream();
        package.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            ZipArchiveEntry entry = archive.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            string relationship = Regex.Match(xml, "embed=\"([^\"]+)\"").Groups[1].Value;
            string references = string.Concat(Regex.Matches(xml, "<w:(header|footer)Reference[^>]*/>")
                .Cast<Match>().Select(match => match.Value));
            if (header != null || footer != null) {
                ReplaceStory(archive, "hdr", "HEADER", header ?? "<w:p/>");
                ReplaceStory(archive, "ftr", "FOOTER", footer ?? "<w:p/>");
            }
            if (styles != null) {
                ZipArchiveEntry part = archive.GetEntry("word/styles.xml")!;
                string stylesXml;
                using (var reader = new StreamReader(part.Open())) stylesXml = reader.ReadToEnd();
                part.Delete();
                using var stylesWriter = new StreamWriter(archive.CreateEntry("word/styles.xml").Open());
                // A default paragraph style of its own, or document defaults, take the place of the package's.
                if (styles.Contains("w:type=\"paragraph\" w:default=\"1\"", StringComparison.Ordinal))
                    stylesXml = Regex.Replace(stylesXml, "(<w:style [^>]*w:type=\"paragraph\"[^>]*) w:default=\"(1|true)\"", "$1");
                if (styles.Contains("<w:docDefaults>", StringComparison.Ordinal))
                    stylesXml = Regex.Replace(stylesXml, "<w:docDefaults>.*?</w:docDefaults>", string.Empty, RegexOptions.Singleline);
                stylesWriter.Write(stylesXml.Replace("</w:styles>", styles + "</w:styles>"));
            }
            entry.Delete();
            using var writer = new StreamWriter(archive.CreateEntry("word/document.xml").Open());
            writer.Write($"<w:document {Namespaces}><w:body>" +
                body.Replace("{image}", relationship) +
                "<w:sectPr>" + references + "<w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"400\" w:footer=\"400\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        package.Position = 0;
        return WordDocument.Load(package);
    }

    /// <summary>Puts new content in the header or footer part that holds the marker, keeping its root and its picture.</summary>
    private static void ReplaceStory(ZipArchive archive, string root, string marker, string content) {
        foreach (ZipArchiveEntry part in archive.Entries.Where(part => part.FullName.EndsWith(".xml", StringComparison.Ordinal)).ToArray()) {
            string xml;
            using (var reader = new StreamReader(part.Open())) xml = reader.ReadToEnd();
            if (!xml.Contains("<w:" + root + " ", StringComparison.Ordinal) || !xml.Contains(marker, StringComparison.Ordinal)) continue;
            string relationship = Regex.Match(xml, "embed=\"([^\"]+)\"").Groups[1].Value;
            string name = part.FullName;
            part.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(name).Open());
            writer.Write($"<w:{root} {Namespaces}>" + content.Replace("{image}", relationship) + $"</w:{root}>");
            return;
        }
        Assert.Fail("The document has no part that holds " + marker + ".");
    }

    private static string Paragraph(string? text, int line, string? content = null, bool center = false) =>
        $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{line}\" w:lineRule=\"auto\"/>{(center ? "<w:jc w:val=\"center\"/>" : null)}</w:pPr>" +
        (content == null ? null : $"<w:r>{content}</w:r>") + (text == null ? null : $"<w:r><w:t>{text}</w:t></w:r>") + "</w:p>";

    private static string Table(double width, string rows, string? properties = null) =>
        $"<w:tbl><w:tblPr>{(properties?.StartsWith("<w:tblpPr", StringComparison.Ordinal) == true ? properties : null)}<w:tblW w:w=\"{Twips(width)}\" w:type=\"dxa\"/>" +
        $"{(properties?.StartsWith("<w:tblBorders", StringComparison.Ordinal) == true ? properties : null)}<w:tblLayout w:type=\"fixed\"/></w:tblPr>" +
        $"<w:tblGrid>{string.Concat(FirstRowWidths(rows).Select(cell => $"<w:gridCol w:w=\"{cell}\"/>"))}</w:tblGrid>{rows}</w:tbl>";

    /// <summary>The cell widths of a table's first row, without those of a table inside one of its cells.</summary>
    private static IEnumerable<string> FirstRowWidths(string rows) =>
        Regex.Matches(Regex.Replace(rows, "<w:tbl>.*?</w:tbl>", string.Empty)
            .Split(new[] { "</w:tr>" }, StringSplitOptions.None)[0], "<w:tcW w:w=\"(\\d+)\"")
            .Cast<Match>().Select(match => match.Groups[1].Value);

    private static string Row(string cells, double height = 0D) =>
        $"<w:tr>{(height > 0D ? $"<w:trPr><w:trHeight w:val=\"{Twips(height)}\"/></w:trPr>" : null)}{cells}</w:tr>";

    private static string Cell(double width, string content, string? properties = null) =>
        $"<w:tc><w:tcPr><w:tcW w:w=\"{Twips(width)}\" w:type=\"dxa\"/>{properties}</w:tcPr>{content}</w:tc>";

    private static string Twips(double points) => ((int)Math.Round(points * 20D)).ToString(CultureInfo.InvariantCulture);
}
