// dotnet add package OfficeIMO.Pdf.CodeGlyphX
using CodeGlyphX;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.CodeGlyphX;

var parcel = new {
    Sscc = "059012345000001238",
    Route = "GDN-07",
    Service = "Next day",
    Weight = "4.2 kg",
    Piece = "1 of 2",
    From = new[] { "Copper Kettle Roasters", "Roastery Yard 3", "31-155 Kraków, Poland" },
    To = new[] { "Marta Zielińska", "Lighthouse Café", "Harbour Street 44", "81-337 Gdynia, Poland" }
};

OfficeColor black = OfficeColor.Black;

PdfDocument.Create(pdf => pdf.Page(page => page
    .Size(Mm(100), Mm(150)).Margin(Mm(0))
    .Canvas(canvas => {
        void Text(string text, double x, double y, double width, double size, bool bold = false, OfficeColor? color = null, OfficeAlignment align = OfficeAlignment.Left) =>
            canvas.Text(new[] { PdfTextRun.Create(text).Bold(bold) }, Mm(x), Mm(y), Mm(width), Pt(size * 1.5), color ?? black, align, Pt(size));
        void Rule(double y) {
            OfficeShape line = OfficeShape.Line(0, 0, Mm(92).ToPoints(), 0);
            line.StrokeColor = black;
            line.StrokeWidth = 1.2;
            canvas.Shape(line, Mm(4), Mm(y));
        }

        // Service and route, readable from across the depot.
        OfficeShape band = OfficeShape.Rectangle(Mm(92).ToPoints(), Mm(20).ToPoints());
        band.FillColor = black;
        band.StrokeWidth = 0;
        canvas.Shape(band, Mm(4), Mm(4));
        Text(parcel.Route, 7, 6.5, 56, 34, bold: true, OfficeColor.White);
        Text(parcel.Service, 60, 11, 33, 14, bold: true, OfficeColor.White, OfficeAlignment.Right);

        Text("From", 4, 27, 20, 7);
        for (int i = 0; i < parcel.From.Length; i++) Text(parcel.From[i], 4, 30.5 + i * 3.8, 60, 8.5);
        Text("Weight", 72, 27, 24, 7);
        Text(parcel.Weight, 72, 30, 24, 12, bold: true);
        Text("Piece", 72, 36.5, 24, 7);
        Text(parcel.Piece, 72, 39.5, 24, 12, bold: true);
        Rule(47);

        Text("To", 4, 49, 20, 8);
        Text(parcel.To[0], 4, 53, 66, 16, bold: true);
        for (int i = 1; i < parcel.To.Length; i++) Text(parcel.To[i], 4, 54.5 + i * 6, 66, 13);
        canvas.QrCode($"https://track.example/{parcel.Sscc}", Mm(73), Mm(51), code => {
            code.Width = Mm(23);
            code.QuietZone = 0;
            code.AltText = "Tracking link";
        });
        Rule(85);

        // The parcel number (SSCC) as a GS1-128 barcode.
        canvas.Barcode(SymbolFormat.Gs1Code128, $"(00){parcel.Sscc}", Mm(8), Mm(91), code => {
            code.Width = Mm(84);
            code.Height = Mm(38);
            code.HumanReadableText = false; // written larger below
            code.AltText = $"Parcel number {parcel.Sscc}";
        });
        Text($"(00) {parcel.Sscc}", 4, 131, 92, 13, bold: true, align: OfficeAlignment.Center);
        Rule(140);
        Text("Keep dry · Fragile", 4, 141.8, 50, 9, bold: true);
        Text("Printed 3 Nov 2026", 46, 141.8, 50, 9, align: OfficeAlignment.Right);
    })), new PdfCreateOptions { Language = "en-GB", Properties = { Title = $"Shipping label {parcel.Sscc}", Author = "Copper Kettle Roasters" } }.TextFallbacks())
    .Save("pdf-shipping-label.pdf");

static OfficeLength Mm(double millimeters) => OfficeLength.Millimeters(millimeters);
static OfficeLength Pt(double points) => OfficeLength.Points(points);
