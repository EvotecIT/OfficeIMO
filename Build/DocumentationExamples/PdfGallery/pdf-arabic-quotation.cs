// dotnet add package OfficeIMO.Pdf
using System.Globalization;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

OfficeColor ink = OfficeColor.Parse("#1D2B3A");
OfficeColor accent = OfficeColor.Parse("#0B6E8A");
OfficeColor muted = OfficeColor.Parse("#5E6E7E");
OfficeColor tint = OfficeColor.Parse("#EEF6F8");

var items = new[] {
    new Item("مكتب خشبي", "خشب البلوط، ١٦٠ × ٨٠ سم", 6, 1450),
    new Item("كرسي مكتب", "ظهر قابل للتعديل", 6, 620),
    new Item("خزانة ملفات", "ثلاثة أدراج مع قفل", 3, 780),
    new Item("طاولة اجتماعات", "تتسع لثمانية أشخاص", 1, 3200),
    new Item("التوصيل والتركيب", "داخل مدينة دبي", 1, 450)
};
decimal net = items.Sum(item => item.Total);
decimal tax = net * 0.05m;

var options = new PdfCreateOptions {
    // The page, its rows and its table columns run from right to left.
    ContentDirection = OfficeTextDirection.RightToLeft,
    DefaultFontSize = Pt(12.5),
    DefaultTextColor = ink,
    Language = "ar",
    Properties = { Title = "عرض سعر رقم ٢٠٢٦/٠٧٤", Author = "أثاث الواحة" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(48), Top = Pt(48), Right = Pt(48), Bottom = Pt(60) } }
};

// Arial has Arabic letters on Windows and macOS. Elsewhere, pass your own files to FontFamily(name, regular, bold).
options = options.OfficeFontFamily("Arial").TextFallbacks();

PdfDocument.Create(pdf => pdf.Page(page => page
    .BackgroundTopBand(Pt(8), accent)
    .Content(content => {
        content.Row(row => {
            row.RelativeColumn(c => c
                .Paragraph(p => p.AddText("أثاث الواحة").Bold().FontSize(Pt(22)).Color(accent), style: Space(2))
                .Paragraph("شارع النخيل ١٢، دبي", color: muted, style: Space(0)));
            row.RelativeColumn(c => c
                .Paragraph(p => p.AddText("عرض سعر").Bold().FontSize(Pt(26)), OfficeAlignment.End, style: Space(2))
                .Paragraph("رقم ٢٠٢٦/٠٧٤", OfficeAlignment.End, muted, Space(0)));
        });
        content.Spacer(Pt(26));
        content.Row(row => {
            row.Gap(Pt(20));
            row.RelativeColumn(c => Block(c, "إلى", "شركة المنارة للاستشارات", "السيدة ليلى حداد"), 1.6);
            row.RelativeColumn(c => Block(c, "التاريخ", "٩ نوفمبر ٢٠٢٦"));
            row.RelativeColumn(c => Block(c, "صالح حتى", "٩ ديسمبر ٢٠٢٦"));
        });
        content.Spacer(Pt(20));
        content.Paragraph("يسرّنا أن نقدّم لكم عرض السعر التالي لتأثيث مكتبكم الجديد.", style: Space(12));

        var rows = new List<PdfTableCell[]> { new[] { Cell("الصنف"), Cell("الكمية"), Cell("سعر الوحدة"), Cell("المجموع") } };
        foreach (Item item in items) {
            rows.Add(new[] {
                PdfTableCell.RichTextCell(new[] { PdfTextRun.Create(item.Name).Bold(), PdfTextRun.LineBreak(), PdfTextRun.Create(item.Note, muted, Pt(11)) }),
                Cell(Number(item.Quantity, "0")), Cell(Money(item.Price)), Cell(Money(item.Total))
            });
        }
        content.Table(rows, new PdfTableOptions { Style = new PdfTableStyle {
            HeaderRowCount = 1,
            BorderColor = null,
            BandedRowFill = null,
            HeaderFill = accent,
            HeaderTextColor = OfficeColor.White,
            HeaderBold = true,
            RowSeparatorColor = OfficeColor.Parse("#D5E2E7"),
            RowSeparatorWidth = Pt(0.75),
            CellPaddingLeft = Pt(10),
            CellPaddingRight = Pt(10),
            CellPaddingTop = Pt(7),
            CellPaddingBottom = Pt(7),
            ColumnWidthWeights = new List<double> { 4, 1.2, 1.6, 1.7 },
            Alignments = new List<OfficeAlignment> { OfficeAlignment.Start, OfficeAlignment.End, OfficeAlignment.End, OfficeAlignment.End }
        } });
        content.Spacer(Pt(16));
        content.Row(row => {
            row.Gap(Pt(24));
            row.RelativeColumn(c => c.Panel(panel => panel
                .Paragraph(p => p.AddText("شروط العرض").Bold().Color(accent), style: Space(4))
                .Paragraph("التسليم خلال ثلاثة أسابيع من تأكيد الطلب. الدفع نصف المبلغ عند الطلب والباقي عند التسليم.", style: Space(0)),
                new PdfPanelStyle { Background = tint, CornerRadius = Pt(6), Padding = OfficeInsets.Uniform(Pt(12)) }), 1.3);
            row.RelativeColumn(c => c.Table(new[] {
                new[] { "المجموع", Money(net) },
                new[] { "ضريبة القيمة المضافة ٥٪", Money(tax) },
                new[] { "الإجمالي بالدرهم", Money(net + tax) }
            }, new PdfTableOptions { Style = new PdfTableStyle {
                HeaderRowCount = 0,
                RowSeparatorColor = OfficeColor.Parse("#D5E2E7"),
                RowSeparatorWidth = Pt(0.75),
                FooterFill = null,
                BorderColor = null,
                BandedRowFill = null,
                FooterRowCount = 1,
                FooterBold = true,
                FooterTextColor = accent,
                FooterSeparatorColor = accent,
                FooterSeparatorWidth = Pt(1.5),
                CellPaddingLeft = Pt(8),
                CellPaddingRight = Pt(8),
                CellPaddingTop = Pt(6),
                CellPaddingBottom = Pt(6),
                ColumnWidthWeights = new List<double> { 1.7, 1 },
                Alignments = new List<OfficeAlignment> { OfficeAlignment.Start, OfficeAlignment.End }
            } }));
        });
    })), options).Save("pdf-arabic-quotation.pdf");

void Block(PdfContentBuilder column, string label, params string[] lines) {
    column.Paragraph(p => p.AddText(label).FontSize(Pt(11)).Color(muted), style: Space(3));
    for (int i = 0; i < lines.Length; i++) {
        bool first = i == 0;
        column.Paragraph(p => p.AddText(lines[i]).Bold(first), style: Space(1));
    }
}

static PdfTableCell Cell(string text) => PdfTableCell.TextCell(text);
static PdfParagraphStyle Space(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);

static string Money(decimal value) => Number(value, "#,##0.00");

// Arabic digits with the Arabic thousands and decimal separators.
static string Number(decimal value, string format) => string.Concat(value.ToString(format, CultureInfo.InvariantCulture)
    .Select(c => c == ',' ? '٬' : c == '.' ? '٫' : char.IsDigit(c) ? (char)('٠' + (c - '0')) : c));

record Item(string Name, string Note, int Quantity, decimal Price) {
    public decimal Total => Quantity * Price;
}
