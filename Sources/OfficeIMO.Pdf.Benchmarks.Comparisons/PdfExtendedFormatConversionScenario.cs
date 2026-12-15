using System.Text;
using OfficeIMO.AsciiDoc;
using OfficeIMO.AsciiDoc.Pdf;
using OfficeIMO.Latex;
using OfficeIMO.Latex.Pdf;
using OfficeIMO.Mhtml;
using OfficeIMO.OneNote;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odp.Pdf;
using OfficeIMO.OpenDocument.Ods.Pdf;
using OfficeIMO.OpenDocument.Odt.Pdf;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

public enum PdfExtendedFormatConversionKind {
    AsciiDoc,
    Latex,
    Mhtml,
    OneNote,
    Odt,
    Ods,
    Odp,
    Visio
}

internal sealed record PdfExtendedFormatConversionScenario(
    PdfExtendedFormatConversionKind Kind,
    byte[] SourceBytes,
    IReadOnlyList<string> RequiredText,
    Func<byte[]> ConvertToPdf) {
    private const string Heading = "EXTENDED FORMAT PDF BENCHMARK";

    internal static PdfExtendedFormatConversionScenario Create(PdfExtendedFormatConversionKind kind) {
        byte[] source = kind switch {
            PdfExtendedFormatConversionKind.AsciiDoc => CreateAsciiDoc(),
            PdfExtendedFormatConversionKind.Latex => CreateLatex(),
            PdfExtendedFormatConversionKind.Mhtml => CreateMhtml(),
            PdfExtendedFormatConversionKind.OneNote => CreateOneNote(),
            PdfExtendedFormatConversionKind.Odt => CreateOdt(),
            PdfExtendedFormatConversionKind.Ods => CreateOds(),
            PdfExtendedFormatConversionKind.Odp => CreateOdp(),
            PdfExtendedFormatConversionKind.Visio => CreateVisio(),
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };

        return new PdfExtendedFormatConversionScenario(
            kind,
            source,
            PdfFormatConversionRecordManifest.CreateRequiredText(Heading),
            () => Convert(kind, source));
    }

    private static byte[] Convert(PdfExtendedFormatConversionKind kind, byte[] source) {
        using var stream = new MemoryStream(source, writable: false);
        return kind switch {
            PdfExtendedFormatConversionKind.AsciiDoc =>
                Serialize(AsciiDocDocument.Parse(Encoding.UTF8.GetString(source)).ToPdf()),
            PdfExtendedFormatConversionKind.Latex =>
                Serialize(LatexDocument.Parse(Encoding.UTF8.GetString(source)).ToPdf()),
            PdfExtendedFormatConversionKind.Mhtml => Serialize(MhtmlDocument.Load(stream).ToPdf()),
            PdfExtendedFormatConversionKind.OneNote => Serialize(OneNoteSection.Load(stream).ToPdf()),
            PdfExtendedFormatConversionKind.Odt => Serialize(OdtDocument.Load(stream).ToPdf()),
            PdfExtendedFormatConversionKind.Ods => Serialize(OdsDocument.Load(stream).ToPdf()),
            PdfExtendedFormatConversionKind.Odp => Serialize(OdpDocument.Load(stream).ToPdf()),
            PdfExtendedFormatConversionKind.Visio => Serialize(VisioDocument.Load(stream).ToPdf()),
            _ => throw new ArgumentOutOfRangeException(nameof(kind))
        };
    }

    private static byte[] Serialize(OfficeIMO.Pdf.PdfDocument pdf) {
        using (pdf) return pdf.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    private static byte[] CreateAsciiDoc() {
        var source = new StringBuilder("= ").Append(Heading).Append("\n\n");
        for (int index = 1; index <= PdfFormatConversionRecordManifest.RecordCount; index++) {
            source.Append("* ").Append(PdfFormatConversionRecordManifest.RecordLine(index)).Append('\n');
        }
        return Encoding.UTF8.GetBytes(source.ToString());
    }

    private static byte[] CreateLatex() {
        var source = new StringBuilder("\\documentclass{article}\n\\begin{document}\n\\section{")
            .Append(Heading)
            .Append("}\n\\begin{itemize}\n");
        for (int index = 1; index <= PdfFormatConversionRecordManifest.RecordCount; index++) {
            source.Append("\\item ").Append(PdfFormatConversionRecordManifest.RecordLine(index)).Append('\n');
        }
        return Encoding.UTF8.GetBytes(source.Append("\\end{itemize}\n\\end{document}\n").ToString());
    }

    private static byte[] CreateMhtml() {
        var html = new StringBuilder("<!doctype html><html><head><meta charset='utf-8'></head><body><h1>")
            .Append(Heading)
            .Append("</h1>");
        for (int index = 1; index <= PdfFormatConversionRecordManifest.RecordCount; index++) {
            html.Append("<p>").Append(PdfFormatConversionRecordManifest.RecordLine(index)).Append("</p>");
        }
        var document = new MhtmlDocument(
            html.Append("</body></html>").ToString(),
            contentLocation: "https://benchmark.officeimo.test/report.html",
            subject: Heading);
        return document.ToBytes();
    }

    private static byte[] CreateOneNote() {
        var section = new OneNoteSection { Name = Heading };
        for (int pageIndex = 0; pageIndex < 12; pageIndex++) {
            var page = new OneNotePage { Title = pageIndex == 0 ? Heading : $"Records {pageIndex + 1}" };
            int first = (pageIndex * 10) + 1;
            for (int index = first; index < first + 10; index++) {
                var paragraph = new OneNoteParagraph();
                paragraph.Runs.Add(new OneNoteTextRun { Text = PdfFormatConversionRecordManifest.RecordLine(index) });
                page.DirectContent.Add(paragraph);
            }
            section.Pages.Add(page);
        }
        using var stream = new MemoryStream();
        section.Save(stream);
        return stream.ToArray();
    }

    private static byte[] CreateOdt() {
        OdtDocument document = OdtDocument.Create();
        document.AddHeading(Heading, 1);
        for (int index = 1; index <= PdfFormatConversionRecordManifest.RecordCount; index++) {
            document.AddParagraph(PdfFormatConversionRecordManifest.RecordLine(index));
        }
        return document.ToBytes();
    }

    private static byte[] CreateOds() {
        OdsDocument document = OdsDocument.Create();
        OdsSheet sheet = document.AddSheet("Report");
        sheet.Cell(0, 0).Text(Heading);
        sheet.Cell(1, 0).Text("Record");
        sheet.Cell(1, 1).Text("Customer and description");
        sheet.Cell(1, 2).Text("Amount");
        sheet.Cell(1, 3).Text("Status");
        for (int index = 1; index <= PdfFormatConversionRecordManifest.RecordCount; index++) {
            int row = index + 1;
            sheet.Cell(row, 0).Text(PdfFormatConversionRecordManifest.RecordMarker(index));
            sheet.Cell(row, 1).Text(PdfFormatConversionRecordManifest.CustomerMarker(index) + " " + PdfFormatConversionRecordManifest.Description);
            sheet.Cell(row, 2).Text(PdfFormatConversionRecordManifest.AmountMarker(index));
            sheet.Cell(row, 3).Text(PdfFormatConversionRecordManifest.StatusMarker(index));
        }
        return document.ToBytes();
    }

    private static byte[] CreateOdp() {
        OdpDocument presentation = OdpDocument.Create();
        for (int slideIndex = 0; slideIndex < 12; slideIndex++) {
            OdpSlide slide = presentation.AddSlide($"Records {slideIndex + 1}");
            int first = (slideIndex * 10) + 1;
            string content = string.Join("\n", Enumerable.Range(first, 10).Select(PdfFormatConversionRecordManifest.RecordLine));
            slide.AddTextBox(
                new OfficeRect(OfficeLength.Centimeters(1.5), OfficeLength.Centimeters(1), OfficeLength.Centimeters(30), OfficeLength.Centimeters(16)),
                slideIndex == 0 ? Heading + "\n" + content : content,
                $"records-{slideIndex + 1}");
        }
        return presentation.ToBytes();
    }

    private static byte[] CreateVisio() {
        VisioDocument document = VisioDocument.Create();
        for (int pageIndex = 0; pageIndex < 12; pageIndex++) {
            VisioPage page = document.AddPage($"Records {pageIndex + 1}", OfficeLength.Inches(8.5), OfficeLength.Inches(11));
            if (pageIndex == 0) {
                page.Shapes.Add(new VisioShape("heading", OfficeLength.Inches(4.25), OfficeLength.Inches(10.4), OfficeLength.Inches(7.5), OfficeLength.Inches(0.4), Heading));
            }
            int first = (pageIndex * 10) + 1;
            for (int offset = 0; offset < 10; offset++) {
                int index = first + offset;
                page.Shapes.Add(new VisioShape(
                    $"record-{index}",
                    OfficeLength.Inches(4.25),
                    OfficeLength.Inches(9.6 - (offset * 0.85)),
                    OfficeLength.Inches(7.5),
                    OfficeLength.Inches(0.6),
                    PdfFormatConversionRecordManifest.RecordLine(index)));
            }
        }
        return document.ToBytes();
    }

}
