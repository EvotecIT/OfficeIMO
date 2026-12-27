// dotnet add package OfficeIMO.Pdf
using System.Globalization;
using OfficeIMO;
using OfficeIMO.Pdf;

OfficeColor ink = OfficeColor.Parse("#1E293B");
OfficeColor muted = OfficeColor.Parse("#64748B");
OfficeColor accent = OfficeColor.Parse("#0F766E");
OfficeColor tint = OfficeColor.Parse("#F0F7F6");

// Sample data: 96 bookings from July to September. Read yours from a database or a CSV file.
var suppliers = new[] {
    (Name: "Baltic Print", Text: "Leaflets and posters", Account: "Marketing", Base: 184.20m),
    (Name: "City Couriers", Text: "Parcel delivery", Account: "Shipping", Base: 46.80m),
    (Name: "Green Desk", Text: "Office supplies", Account: "Office", Base: 72.35m),
    (Name: "Hotel Meridian", Text: "Two nights, client visit", Account: "Travel", Base: 268.00m),
    (Name: "Northline Rail", Text: "Return ticket", Account: "Travel", Base: 88.50m),
    (Name: "Studio Forma", Text: "Photo editing", Account: "Marketing", Base: 325.00m),
    (Name: "Volt Energy", Text: "Electricity", Account: "Premises", Base: 412.75m)
};
var bookings = Enumerable.Range(0, 96).Select(i => {
    var supplier = suppliers[(i * 5 + i / 7) % suppliers.Length];
    return new Booking(new DateOnly(2026, 7, 1).AddDays(i * 23 / 24), 4101 + i, supplier.Name, supplier.Text, supplier.Account, supplier.Base + (i * 37 % 50) * 1.15m);
}).ToArray();

var style = new PdfTableStyle {
    HeaderRowCount = 1,
    BorderColor = null,
    BandedRowFill = null,
    HeaderFill = accent,
    HeaderTextColor = OfficeColor.White,
    HeaderBold = true,
    FooterRowCount = 1,
    FooterFill = tint,
    FooterBold = true,
    FooterSeparatorColor = accent,
    FooterSeparatorWidth = Pt(1),
    RowSeparatorColor = OfficeColor.Parse("#E2E8F0"),
    RowSeparatorWidth = Pt(0.5),
    FontSize = Pt(9),
    CellPaddingLeft = Pt(7),
    CellPaddingRight = Pt(7),
    CellPaddingTop = Pt(4.5),
    CellPaddingBottom = Pt(4.5),
    ColumnWidthWeights = new List<double> { 1.25, 0.9, 1.9, 2.6, 1.3, 1.5 },
    Alignments = Enumerable.Range(0, 6).Select(i => i == 5 ? OfficeAlignment.Right : OfficeAlignment.Left).ToList()
};

// The amounts at each page break follow the rows that really landed on the page.
var summary = style.PageSummary = new PdfTablePageSummary();
PdfTableAggregate amount = summary.Sum("amount", column: 5, format: "N2");
summary.AddContinuationHeaderRow("", "", "Brought forward", "", "", amount.BroughtForwardToken);
summary.AddPageFooterRow("", "", "Carried forward", "", "", amount.RunningToken);

var rows = new List<string[]> { new[] { "Date", "No.", "Supplier", "Description", "Account", "Amount, €" } };
rows.AddRange(bookings.Select(b => new[] {
    b.Date.ToString("dd MMM yyyy", CultureInfo.InvariantCulture), b.Number.ToString(CultureInfo.InvariantCulture),
    b.Supplier, b.Text, b.Account, Money(b.Amount)
}));
rows.Add(new[] { "", "", "Total", "", "", amount.RunningToken });

var options = new PdfCreateOptions {
    DefaultFontSize = Pt(10),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = "Expense ledger, third quarter 2026", Author = "Marlow Outdoor" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(40), Top = Pt(56), Right = Pt(40), Bottom = Pt(52) } }
};

PdfDocument.Create(pdf => pdf.Page(page => page
    .Header(header => header.FontSize(Pt(8.5)).Color(muted).Zones("Marlow Outdoor", null, "Expense ledger · Q3 2026"))
    .Footer(footer => footer.FontSize(Pt(8.5)).Color(muted).Zones("Printed 2 October 2026", null, "Page {page} of {pages}"))
    .Content(content => {
        content.Title("Expense ledger");
        content.Paragraph("1 July to 30 September 2026, all accounts", color: muted, style: Space(10));
        content.Row(row => {
            row.Gap(Pt(10));
            foreach (var account in bookings.GroupBy(b => b.Account).OrderByDescending(g => g.Sum(b => b.Amount))) {
                row.RelativeColumn(c => c.Panel(panel => panel
                    .Paragraph(p => p.AddText(account.Key).FontSize(Pt(8.5)).Color(muted), style: Space(1))
                    .Paragraph(p => p.AddText(Money(account.Sum(b => b.Amount))).Bold().FontSize(Pt(12)), style: Space(0)),
                    new PdfPanelStyle { Background = tint, CornerRadius = Pt(5), Padding = OfficeInsets.Uniform(Pt(9)) }));
            }
        });
        content.Spacer(Pt(14));
        content.Table(rows, new PdfTableOptions { Style = style });
    })), options).Save("pdf-expense-ledger.pdf");

static string Money(decimal value) => value.ToString("N2", CultureInfo.InvariantCulture);
static PdfParagraphStyle Space(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);

record Booking(DateOnly Date, int Number, string Supplier, string Text, string Account, decimal Amount);
