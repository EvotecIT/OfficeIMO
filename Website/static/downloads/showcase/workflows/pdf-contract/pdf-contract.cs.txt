// dotnet add package OfficeIMO.Pdf
using OfficeIMO;
using OfficeIMO.Pdf;

const string Client = "Marlow Outdoor Ltd";
const string Supplier = "Pine & Fjord Studio";

OfficeColor ink = OfficeColor.Parse("#22262B");
OfficeColor muted = OfficeColor.Parse("#6A7078");
OfficeColor line = OfficeColor.Parse("#9AA1A9");

var clauses = new (string Title, string[] Points)[] {
    ("Services", new[] {
        "The Supplier designs and maintains the Client's online shop, as described in Schedule A.",
        "Work outside Schedule A starts only after both parties agree on its price and date in writing.",
        "The Supplier may use subcontractors and stays responsible for their work."
    }),
    ("Fees and payment", new[] {
        "The Client pays a monthly fee of €4,200, plus VAT where it applies.",
        "Invoices are sent on the first working day of the month and are due within 14 days.",
        "Approved travel costs are charged at cost, with receipts."
    }),
    ("Service levels", new[] {
        "The Supplier answers urgent requests within four working hours and other requests within two working days.",
        "Planned maintenance is announced at least five working days ahead and takes place outside shop opening hours."
    }),
    ("Rights to the work", new[] {
        "Rights to finished work pass to the Client when the invoice for that work is paid.",
        "The Supplier keeps the rights to tools and methods it had before this agreement, and the Client may use them as part of the finished work."
    }),
    ("Confidentiality", new[] {
        "Each party keeps the other's business information private during this agreement and for three years after it ends.",
        "This does not cover information that is already public or that the law requires a party to disclose."
    }),
    ("Term and ending", new[] {
        "This agreement starts on 1 December 2026 and runs for twelve months.",
        "Either party may end it with 60 days' written notice.",
        "When it ends, the Supplier hands over all files, passwords and documentation within ten working days."
    }),
    ("Changes and law", new[] {
        "Changes to this agreement are valid only in writing and signed by both parties.",
        "The laws of Ireland apply. Disputes go to the court for the Supplier's registered office."
    })
};

var options = new PdfCreateOptions {
    DefaultFont = PdfStandardFont.TimesRoman,
    DefaultFontSize = Pt(11),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = "Service agreement", Author = Supplier },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(72), Top = Pt(72), Right = Pt(72), Bottom = Pt(72) } }
};
var clientArea = new PdfLayoutPositionCapture();
var supplierArea = new PdfLayoutPositionCapture();

byte[] bytes = PdfDocument.Create(pdf => pdf.Page(page => page
    .Header(header => header.FontSize(Pt(8.5)).Color(muted).Zones("Service agreement", null, "PF-2026-031"))
    .Footer(footer => footer.FontSize(Pt(8.5)).Color(muted).Zones($"{Supplier} · {Client}", null, "Page {page} of {pages}"))
    .Content(content => {
        content.Title("Service agreement", OfficeAlignment.Center, style: new PdfHeadingStyle { FontSize = Pt(26), Color = ink, SpacingAfter = Pt(4) });
        content.Paragraph("dated 16 November 2026", OfficeAlignment.Center, muted, After(20));

        content.Paragraph(p => {
            p.AddText(Client).Bold();
            p.AddText(", 18 Quay Street, Galway, Ireland (the ");
            p.AddText("Client").Bold();
            p.AddText("), and ");
            p.AddText(Supplier).Bold();
            p.AddText(", 12 Harbour Lane, Cork, Ireland (the ");
            p.AddText("Supplier").Bold();
            p.AddText("), agree as follows.");
        }, OfficeAlignment.Justify, style: After(12));

        for (int i = 0; i < clauses.Length; i++) {
            content.H2($"{i + 1}. {clauses[i].Title}", new PdfHeadingStyle { FontSize = Pt(13), Color = ink, SpacingBefore = Pt(12), SpacingAfter = Pt(4), KeepWithNext = true });
            for (int k = 0; k < clauses[i].Points.Length; k++) {
                string number = $"{i + 1}.{k + 1}", text = clauses[i].Points[k];
                // The number hangs in the margin of the paragraph.
                var style = After(5);
                style.IndentStart = Pt(30);
                style.FirstLineIndent = Pt(-30);
                style.DefaultTabStopWidth = Pt(30);
                content.Paragraph(p => {
                    p.AddText(number).Color(muted);
                    p.AddTab();
                    p.AddText(text);
                }, style: style);
            }
        }

        content.Element(element => element.KeepTogether().Spacing(before: Pt(22)).Content(signing => {
            signing.Paragraph("Signed by the parties:", style: After(10));
            signing.Row(row => {
                row.Gap(Pt(36));
                row.RelativeColumn(column => Signatory(column, clientArea, "For the Client", "Anna Lindqvist", "Managing director"));
                row.RelativeColumn(column => Signatory(column, supplierArea, "For the Supplier", "Tomasz Bielik", "Owner"));
            });
        }));
    })), options).ToBytes();

// Layout is known now, so put a clickable signature field over each empty box.
PdfDocument contract = PdfDocument.Load(bytes);
contract.Forms.Edit(form => {
    Place(form, "Client.Signature", clientArea.Last!);
    Place(form, "Supplier.Signature", supplierArea.Last!);
});
contract.Save("pdf-contract.pdf");

void Signatory(PdfContentBuilder column, PdfLayoutPositionCapture area, string role, string name, string title) {
    column.Paragraph(p => p.AddText(role).Color(muted), style: After(0));
    column.Flow(box => box.Spacer(Pt(54)), capture: area);
    column.HorizontalRule(Pt(0.75), line, Pt(0), Pt(6));
    column.Paragraph(p => p.AddText(name).Bold(), style: After(0));
    column.Paragraph(title, style: After(0));
}

static void Place(PdfAcroFormEditSession form, string name, PdfLayoutRegion area) => form.PlaceSignatureField(
    name, area.PageNumber, area.X.ToPoints(), area.Y.ToPoints(), area.Width.ToPoints(), area.Height.ToPoints());

static PdfParagraphStyle After(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after), LineSpacing = OfficeLineSpacing.Multiple(1.3) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);
