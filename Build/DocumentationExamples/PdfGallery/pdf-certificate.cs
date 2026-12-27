// dotnet add package OfficeIMO.Pdf
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

const string Name = "Helena Marques";
const string Course = "Safe Rope Access, Level 2";

OfficeColor navy = OfficeColor.Parse("#14213D");
OfficeColor gold = OfficeColor.Parse("#B8892B");
OfficeColor muted = OfficeColor.Parse("#5C6478");

var options = new PdfCreateOptions {
    DefaultFont = PdfStandardFont.TimesRoman,
    DefaultTextColor = navy,
    Language = "en-GB",
    Properties = { Title = $"Certificate for {Name}", Author = "Northridge Training Centre" }
};

PdfDocument.Create(pdf => pdf.Page(page => page
    .Size(OfficePageSizes.A4).Landscape().Margin(Pt(0))
    .Background(OfficeColor.Parse("#FFFDF7"))
    // Two frames and a filled corner in each direction.
    .BackgroundRectangle(Pt(24), Pt(24), Pt(794), Pt(547), stroke: navy, strokeWidth: Pt(2.5))
    .BackgroundRectangle(Pt(32), Pt(32), Pt(778), Pt(531), stroke: gold, strokeWidth: Pt(0.75))
    .Canvas(canvas => {
        void Centered(string text, double top, double size, OfficeColor color, PdfStandardFont font) =>
            canvas.Text(text, Pt(60), Pt(top), Pt(722), Pt(size * 1.6), Pt(size), color, OfficeAlignment.Center, font);

        Centered("NORTHRIDGE TRAINING CENTRE", 78, 13, gold, PdfStandardFont.TimesBold);
        Centered("Certificate of completion", 108, 40, navy, PdfStandardFont.TimesRoman);
        Centered("This certifies that", 192, 15, muted, PdfStandardFont.TimesItalic);
        Centered(Name, 220, 46, navy, PdfStandardFont.TimesBoldItalic);
        canvas.Shape(Rule(360, gold, 1), Pt(241), Pt(292));
        Centered("completed the 32-hour course and passed the practical assessment in", 312, 15, muted, PdfStandardFont.TimesItalic);
        Centered(Course, 340, 24, navy, PdfStandardFont.TimesBold);

        // The seal: a gold disc, a thin ring and the year.
        canvas.Shape(Disc(92, gold, null), Pt(375), Pt(426));
        canvas.Shape(Disc(80, null, OfficeColor.White), Pt(381), Pt(432));
        canvas.Text("LEVEL 2", Pt(375), Pt(450), Pt(92), Pt(16), Pt(10), OfficeColor.White, OfficeAlignment.Center, PdfStandardFont.TimesBold);
        canvas.Text("2026", Pt(375), Pt(463), Pt(92), Pt(36), Pt(22), OfficeColor.White, OfficeAlignment.Center, PdfStandardFont.TimesBold);

        Signature(canvas, 96, "Ingrid Solberg", "Course director");
        Signature(canvas, 546, "14 October 2026", "Certificate NTC-26-0417");
    })), options).Save("pdf-certificate.pdf");

void Signature(PdfPageCanvas canvas, double left, string first, string second) {
    canvas.Text(first, Pt(left), Pt(462), Pt(200), Pt(22), Pt(15), navy, OfficeAlignment.Center, PdfStandardFont.TimesItalic);
    canvas.Shape(Rule(200, muted, 0.75), Pt(left), Pt(486));
    canvas.Text(second, Pt(left), Pt(492), Pt(200), Pt(18), Pt(11), muted, OfficeAlignment.Center, PdfStandardFont.TimesRoman);
}

static OfficeShape Rule(double width, OfficeColor color, double thickness) {
    OfficeShape shape = OfficeShape.Line(0, 0, width, 0);
    shape.StrokeColor = color;
    shape.StrokeWidth = thickness;
    return shape;
}

static OfficeShape Disc(double size, OfficeColor? fill, OfficeColor? stroke) {
    OfficeShape shape = OfficeShape.Ellipse(size, size);
    shape.FillColor = fill;
    shape.StrokeColor = stroke;
    shape.StrokeWidth = stroke is null ? 0 : 1;
    return shape;
}

static OfficeLength Pt(double points) => OfficeLength.Points(points);
