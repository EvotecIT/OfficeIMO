// dotnet add package OfficeIMO.Pdf
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

OfficeColor ink = OfficeColor.Parse("#24303A");
OfficeColor accent = OfficeColor.Parse("#C2562D");
OfficeColor muted = OfficeColor.Parse("#69757F");

var options = new PdfCreateOptions {
    DefaultFontSize = Pt(10.5),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = "Your exhibition stand for spring 2027", Author = "Lantern & Oak" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Mm(25), Top = Mm(20), Right = Mm(25), Bottom = Mm(28) } }
};

PdfDocument.Create(pdf => pdf.Page(page => page
    .Footer(footer => footer.Content(content => content
        .HorizontalRule(Pt(0.75), OfficeColor.Parse("#D9DEE2"), Pt(0), Pt(6))
        .Row(row => {
            row.Gap(Pt(12));
            foreach (string text in new[] { "Lantern & Oak\nTimber Row 9\n61-748 Poznań", "+48 61 555 01 42\nhello@lanternoak.example\nlanternoak.example", "Company no. 0000417265\nVAT PL7811234563\nRegistered in Poznań" })
                row.RelativeColumn(c => c.Paragraph(p => p.AddText(text).FontSize(Pt(8)), color: muted, style: Space(0)));
        }), distanceFromEdge: Mm(10)))
    .Content(content => {
        content.Row(row => {
            row.Gap(Pt(10));
            row.FixedColumn(Pt(34), c => c.Drawing(Lantern(), spacingBefore: Pt(0), spacingAfter: Pt(0), style: new PdfDrawingStyle { Decorative = true }));
            row.RelativeColumn(c => c
                .Paragraph(p => p.AddText("Lantern & Oak").Bold().FontSize(Pt(19)), style: Space(0))
                .Paragraph(p => p.AddText("Exhibition stands and shop interiors").FontSize(Pt(9)).Color(muted), style: Space(0)));
        });

        // The address starts 50 mm from the top edge, where a window envelope shows it.
        content.Spacer(Mm(16));
        content.Paragraph(p => p.AddText("Lantern & Oak · Timber Row 9 · 61-748 Poznań").FontSize(Pt(7.5)).Color(muted), style: Space(4));
        foreach (string line in new[] { "Nordvik Instruments AS", "Mr Henrik Aas", "Fjordgata 21", "7010 Trondheim", "Norway" })
            content.Paragraph(line, style: Space(1));

        content.Spacer(Mm(12));
        content.Paragraph("Poznań, 9 November 2026", OfficeAlignment.Right, muted, Space(16));
        content.Paragraph(p => p.AddText("Your exhibition stand for spring 2027").Bold().FontSize(Pt(13)).Color(accent), style: Space(12));

        content.Paragraph("Dear Mr Aas,", style: Space(9));
        content.Paragraph("Thank you for showing us round your workshop last week. We now have a clear picture of how you want visitors to meet your instruments: on a bench, with room to pick them up and try them.", style: Space(9));
        content.Paragraph("We propose a stand of 24 square metres in oiled ash, open on two sides. It packs into six crates, and two people can build it in four hours. The same parts make a smaller stand of 12 square metres, so you can use it at regional fairs too.", style: Space(9));
        content.Paragraph("These are the dates we suggest:", style: Space(5));
        content.List(new[] {
            "27 November: drawings and a material sample for your approval",
            "15 January: the finished stand set up in our workshop, for you to walk through",
            "22 February: delivery to the fair in Oslo, with two of our joiners on site"
        }, style: new PdfListStyle { MarkerColor = accent, ItemSpacing = Pt(3), SpacingAfter = Pt(9) });
        content.Paragraph("The price is €18,400 including transport and assembly in Oslo. It is valid until 30 November. To go ahead, reply to this letter by email and we will reserve the workshop time the same day.", style: Space(9));
        content.Paragraph("I will call you on Thursday to answer any questions.", style: Space(14));
        content.Paragraph("Yours sincerely,", style: Space(4));
        content.Drawing(Handwriting(), spacingBefore: Pt(0), spacingAfter: Pt(2), style: new PdfDrawingStyle { AltText = "Signature of Zofia Wrona" });
        content.Paragraph(p => p.AddText("Zofia Wrona").Bold(), style: Space(0));
        content.Paragraph("Head of projects", color: muted, style: Space(0));
    })), options.TextFallbacks()).Save("pdf-business-letter.pdf");

// Vector drawings stay sharp in print. Use content.Image(bytes, width, height) for a logo or signature file.
OfficeDrawing Lantern() {
    var drawing = new OfficeDrawing(34, 40);
    void Add(OfficeShape shape, double x, double y, OfficeColor color) {
        shape.FillColor = color;
        shape.StrokeWidth = 0;
        drawing.AddShape(shape, x, y);
    }
    Add(OfficeShape.RoundedRectangle(34, 40, 6), 0, 0, accent);
    Add(OfficeShape.RoundedRectangle(16, 20, 3), 9, 12, OfficeColor.White);
    Add(OfficeShape.Rectangle(8, 3), 13, 7, OfficeColor.White);
    Add(OfficeShape.Ellipse(6, 9), 14, 18, accent);
    return drawing;
}

OfficeDrawing Handwriting() {
    OfficeShape stroke = OfficeShape.Path(
        OfficePathCommand.MoveTo(2, 8),
        OfficePathCommand.CubicBezierTo(14, 2, 26, 2, 22, 8),
        OfficePathCommand.CubicBezierTo(16, 16, 6, 24, 4, 28),
        OfficePathCommand.CubicBezierTo(16, 24, 28, 28, 34, 20),
        OfficePathCommand.CubicBezierTo(38, 12, 46, 14, 42, 22),
        OfficePathCommand.CubicBezierTo(38, 30, 52, 28, 56, 16),
        OfficePathCommand.CubicBezierTo(60, 2, 68, 4, 60, 20),
        OfficePathCommand.CubicBezierTo(56, 32, 74, 26, 80, 18),
        OfficePathCommand.CubicBezierTo(86, 12, 90, 28, 98, 20),
        OfficePathCommand.CubicBezierTo(108, 10, 112, 26, 134, 16));
    stroke.StrokeColor = OfficeColor.Parse("#1D3F72");
    stroke.StrokeWidth = 1.6;
    var drawing = new OfficeDrawing(140, 34);
    drawing.AddShape(stroke, 0, 0);
    return drawing;
}

static PdfParagraphStyle Space(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after), LineSpacing = OfficeLineSpacing.Multiple(1.35) };
static OfficeLength Mm(double millimeters) => OfficeLength.Millimeters(millimeters);
static OfficeLength Pt(double points) => OfficeLength.Points(points);
