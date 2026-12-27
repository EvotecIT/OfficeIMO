// dotnet add package OfficeIMO.Pdf
using System.Globalization;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

var coffees = new[] {
    new Coffee("Yirga Hills", "Ethiopia · washed", "Jasmine, lemon, honey", 14.50m, "#E9A23B"),
    new Coffee("Finca Aurora", "Colombia · washed", "Red apple, caramel, almond", 13.20m, "#C8553D"),
    new Coffee("Serra Azul", "Brazil · natural", "Hazelnut, cocoa, low acidity", 11.80m, "#2F6690"),
    new Coffee("Kirinyaga Peak", "Kenya · washed", "Blackcurrant, grapefruit", 15.90m, "#7B2D43"),
    new Coffee("Lago Verde", "Guatemala · honey", "Orange, milk chocolate", 13.60m, "#4F772D"),
    new Coffee("Night Shift", "Decaf blend · sugarcane", "Toffee, fig, cinnamon", 12.90m, "#4A4E69")
};
var tiers = new[] {
    new[] { "Your order", "250 g bags", "1 kg bags", "Delivery" },
    new[] { "Up to 5 kg", "List price", "10% off", "€6.90" },
    new[] { "5 to 20 kg", "5% off", "18% off", "Free" },
    new[] { "Over 20 kg", "12% off", "25% off", "Free, next day" }
};

OfficeColor ink = OfficeColor.Parse("#2B2118");
OfficeColor muted = OfficeColor.Parse("#75675A");
OfficeColor paper = OfficeColor.Parse("#FBF6EF");
OfficeColor rust = OfficeColor.Parse("#A44A1F");

var options = new PdfCreateOptions {
    DefaultFontSize = Pt(10),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = "Wholesale price list, winter 2026", Author = "Copper Kettle Roasters" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(42), Top = Pt(40), Right = Pt(42), Bottom = Pt(52) } }
};

PdfDocument.Create(pdf => pdf.Page(page => page
    .Background(paper)
    .Footer(footer => footer.FontSize(Pt(8)).Color(muted).Zones("Prices in euros without VAT, valid until 28 February 2027", null, "orders@copperkettle.example"))
    .Content(content => {
        content.Row(row => {
            row.RelativeColumn(c => c
                .Paragraph(p => p.AddText("Copper Kettle Roasters").Bold().Color(rust), style: Space(0))
                .Title("Wholesale price list"), 2);
            row.RelativeColumn(c => c.Paragraph("Winter 2026", OfficeAlignment.Right, muted));
        });
        content.Paragraph("Six coffees, roasted to order every Monday and Thursday. Prices are for a 250 g bag.", color: muted, style: Space(14));

        // Three cards in a row, as many rows as the list needs.
        foreach (Coffee[] group in coffees.Chunk(3)) {
            content.Row(row => {
                row.Gap(Pt(12));
                foreach (Coffee coffee in group) row.RelativeColumn(column => Card(column, coffee));
            });
            content.Spacer(Pt(12));
        }

        content.H2("Order more, pay less", new PdfHeadingStyle { FontSize = Pt(15), Color = ink, SpacingBefore = Pt(4), SpacingAfter = Pt(6) });
        content.Table(tiers, new PdfTableOptions { Style = new PdfTableStyle {
            HeaderRowCount = 1,
            HeaderFill = ink,
            HeaderTextColor = OfficeColor.White,
            HeaderBold = true,
            BorderColor = null,
            BandedRowFill = OfficeColor.Parse("#F3EADD"),
            CellPaddingLeft = Pt(10),
            CellPaddingRight = Pt(10),
            CellPaddingTop = Pt(7),
            CellPaddingBottom = Pt(7),
            ColumnWidthWeights = new List<double> { 1.2, 1, 1.1, 1 }
        } });
    })), options).Save("pdf-price-list.pdf");

void Card(PdfContentBuilder column, Coffee coffee) => column.Panel(card => card
    .Drawing(Bag(OfficeColor.Parse(coffee.Color)), OfficeAlignment.Center, Pt(0), Pt(8), new PdfDrawingStyle { AltText = $"Bag of {coffee.Name}" })
    .Paragraph(p => p.AddText(coffee.Name).Bold().FontSize(Pt(13)), style: Space(1))
    .Paragraph(p => p.AddText(coffee.Origin).FontSize(Pt(9)).Color(muted), style: Space(5))
    .Paragraph(p => p.AddText(coffee.Taste).FontSize(Pt(9.5)), style: Space(6))
    .Paragraph(p => p.AddText("€" + coffee.Price.ToString("0.00", CultureInfo.InvariantCulture)).Bold().FontSize(Pt(14)).Color(rust), style: Space(0)),
    new PdfPanelStyle { Background = OfficeColor.White, BorderColor = OfficeColor.Parse("#E8DCCB"), BorderWidth = Pt(0.75), CornerRadius = Pt(8), Padding = OfficeInsets.Uniform(Pt(12)) });

// A drawn coffee bag. Use content.Image(bytes, width, height) to show a photo instead.
OfficeDrawing Bag(OfficeColor color) {
    var drawing = new OfficeDrawing(76, 104);
    void Add(OfficeShape shape, double x, double y, OfficeColor fill) {
        shape.FillColor = fill;
        shape.StrokeWidth = 0;
        drawing.AddShape(shape, x, y);
    }
    Add(OfficeShape.RoundedRectangle(76, 96, 6), 0, 8, color);
    Add(OfficeShape.Rectangle(76, 11), 0, 0, ink);
    Add(OfficeShape.RoundedRectangle(52, 48, 3), 12, 34, paper);
    Add(OfficeShape.Ellipse(20, 28), 28, 44, color);
    OfficeShape seam = OfficeShape.Line(0, 0, 0, 28);
    seam.StrokeColor = paper;
    seam.StrokeWidth = 2;
    drawing.AddShape(seam, 38, 44);
    return drawing;
}

static PdfParagraphStyle Space(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);

record Coffee(string Name, string Origin, string Taste, decimal Price, string Color);
