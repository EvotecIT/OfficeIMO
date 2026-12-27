// dotnet add package OfficeIMO.Pdf
using System.Globalization;
using OfficeIMO;
using OfficeIMO.Pdf;

// The data. Replace it with your own order.
var invoice = new {
    Number = "2026-0148",
    Issued = new DateOnly(2026, 11, 3),
    Due = new DateOnly(2026, 11, 17),
    TaxRate = 0.23m,
    Lines = new[] {
        new Line("Brand workshop", "Two sessions with the product team", 2, 640m),
        new Line("Website design", "Home, product and checkout pages", 1, 3_850m),
        new Line("Photography", "Half-day studio shoot, 24 edited images", 1, 980m),
        new Line("Printed lookbook", "48 pages, uncoated paper", 250, 6.40m),
        new Line("Delivery", "Courier to Galway", 1, 45m)
    }
};
decimal net = invoice.Lines.Sum(line => line.Total);
decimal tax = Math.Round(net * invoice.TaxRate, 2);

OfficeColor ink = OfficeColor.Parse("#16302B");
OfficeColor accent = OfficeColor.Parse("#1F7A63");
OfficeColor muted = OfficeColor.Parse("#5F716C");
OfficeColor tint = OfficeColor.Parse("#EEF5F2");
OfficeColor hairline = OfficeColor.Parse("#D5E1DD");

var options = new PdfCreateOptions {
    DefaultFontSize = Pt(10),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = $"Invoice {invoice.Number}", Author = "Pine & Fjord Studio" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(48), Top = Pt(48), Right = Pt(48), Bottom = Pt(64) } }
};

PdfDocument.Create(pdf => pdf.Page(page => page
    .BackgroundTopBand(Pt(8), accent)
    .Footer(footer => footer.FontSize(Pt(8)).Color(muted)
        .Zones("Pine & Fjord Studio · 12 Harbour Lane, Cork", null, "Page {page} of {pages}"))
    .Content(content => {
        content.Row(row => {
            row.RelativeColumn(left => left
                .Paragraph(p => p.AddText("Pine & Fjord").Bold().FontSize(Pt(20)).Color(accent), style: Tight(0))
                .Paragraph(p => p.AddText("Design studio").Color(muted)));
            row.RelativeColumn(right => right
                .Paragraph(p => p.AddText("Invoice").Bold().FontSize(Pt(28)), OfficeAlignment.Right, style: Tight(0))
                .Paragraph(p => p.AddText($"No. {invoice.Number}").Color(muted), OfficeAlignment.Right));
        });

        content.Spacer(Pt(26));
        content.Row(row => {
            row.Gap(Pt(24));
            row.RelativeColumn(column => Block(column, "Billed to",
                "Marlow Outdoor Ltd", "Anna Lindqvist", "18 Quay Street", "Galway, Ireland"), 1.5);
            row.RelativeColumn(column => Block(column, "Issued", Date(invoice.Issued)));
            row.RelativeColumn(column => Block(column, "Payment due", Date(invoice.Due)));
        });
        content.Spacer(Pt(22));

        // Item name in bold with a grey description under it, then the numbers.
        var rows = new List<PdfTableCell[]> {
            new[] { Cell("Description"), Cell("Quantity"), Cell("Unit price"), Cell("Amount") }
        };
        foreach (Line line in invoice.Lines) {
            rows.Add(new[] {
                PdfTableCell.RichTextCell(new[] {
                    PdfTextRun.Create(line.Name).Bold(), PdfTextRun.LineBreak(),
                    PdfTextRun.Create(line.Note, muted, Pt(9))
                }),
                Cell(line.Quantity.ToString(CultureInfo.InvariantCulture)), Cell(Money(line.UnitPrice)), Cell(Money(line.Total))
            });
        }
        content.Table(rows, new PdfTableOptions { Style = new PdfTableStyle {
            HeaderRowCount = 1,
            BorderColor = null,
            BandedRowFill = null,
            HeaderFill = accent,
            HeaderTextColor = OfficeColor.White,
            HeaderBold = true,
            RowSeparatorColor = hairline,
            RowSeparatorWidth = Pt(0.75),
            CellPaddingLeft = Pt(10),
            CellPaddingRight = Pt(10),
            CellPaddingTop = Pt(8),
            CellPaddingBottom = Pt(8),
            ColumnWidthWeights = new List<double> { 5, 1.4, 1.7, 1.9 },
            Alignments = new List<OfficeAlignment> { OfficeAlignment.Left, OfficeAlignment.Right, OfficeAlignment.Right, OfficeAlignment.Right }
        } });

        content.Spacer(Pt(16));
        content.Row(row => {
            row.Gap(Pt(28));
            row.RelativeColumn(column => column.Panel(panel => panel
                .Paragraph(p => p.AddText("How to pay").Bold().Color(accent), style: Tight(4))
                .Paragraph("Bank transfer to Pine & Fjord Studio", style: Tight(2))
                .Paragraph("IBAN IE29 AIBK 9311 5212 3456 78", style: Tight(2))
                .Paragraph($"Reference {invoice.Number}", style: Tight(0)),
                new PdfPanelStyle { Background = tint, CornerRadius = Pt(6), Padding = OfficeInsets.Uniform(Pt(12)) }), 1.35);
            row.RelativeColumn(column => column.Table(new[] {
                new[] { "Net total", Money(net) },
                new[] { $"VAT {invoice.TaxRate:P0}", Money(tax) },
                new[] { "Total due", "€" + Money(net + tax) }
            }, new PdfTableOptions { Style = new PdfTableStyle {
                HeaderRowCount = 0,
                RowSeparatorColor = hairline,
                RowSeparatorWidth = Pt(0.75),
                FooterFill = null,
                BorderColor = null,
                BandedRowFill = null,
                FooterRowCount = 1,
                FooterBold = true,
                FooterFontSize = Pt(13),
                FooterTextColor = accent,
                FooterSeparatorColor = accent,
                FooterSeparatorWidth = Pt(1.5),
                CellPaddingLeft = Pt(10),
                CellPaddingRight = Pt(10),
                CellPaddingTop = Pt(6),
                CellPaddingBottom = Pt(6),
                ColumnWidthWeights = new List<double> { 1, 1.2 },
                Alignments = new List<OfficeAlignment> { OfficeAlignment.Left, OfficeAlignment.Right }
            } }));
        });

        content.Spacer(Pt(24));
        content.Paragraph(p => {
            p.AddText("Questions about this invoice? Write to ");
            p.AddHyperlink("accounts@pinefjord.example", "mailto:accounts@pinefjord.example", accent);
            p.AddText(".");
        }, color: muted);
    })), options).Save("pdf-invoice.pdf");

void Block(PdfContentBuilder column, string label, params string[] lines) {
    column.Paragraph(p => p.AddText(label).FontSize(Pt(9)).Color(muted), style: Tight(3));
    for (int i = 0; i < lines.Length; i++) {
        bool first = i == 0;
        column.Paragraph(p => p.AddText(lines[i]).Bold(first), style: Tight(1));
    }
}

static PdfTableCell Cell(string text) => PdfTableCell.TextCell(text);
static PdfParagraphStyle Tight(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);
static string Money(decimal value) => value.ToString("N2", CultureInfo.InvariantCulture);
static string Date(DateOnly value) => value.ToString("d MMMM yyyy", CultureInfo.InvariantCulture);

record Line(string Name, string Note, int Quantity, decimal UnitPrice) {
    public decimal Total => Quantity * UnitPrice;
}
