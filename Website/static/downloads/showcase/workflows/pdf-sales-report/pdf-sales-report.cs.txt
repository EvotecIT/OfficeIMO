// dotnet add package OfficeIMO.Pdf
using System.Globalization;
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;

// Write numbers the English way on every computer.
CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-GB");

string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep" };
double[] thisYear = { 412, 438, 465, 452, 498, 531, 549, 572, 618 };
double[] lastYear = { 396, 412, 431, 436, 456, 471, 486, 497, 517 };
var regions = new[] {
    new Region("Nordics", 1482, 1296, 1450),
    new Region("Central Europe", 1207, 1088, 1260),
    new Region("United Kingdom", 968, 902, 940),
    new Region("Iberia", 531, 419, 500),
    new Region("Italy", 347, 397, 420)
};

OfficeColor ink = OfficeColor.Parse("#1B2140");
OfficeColor accent = OfficeColor.Parse("#3D5AFE");
OfficeColor soft = OfficeColor.Parse("#B9C4F5");
OfficeColor muted = OfficeColor.Parse("#626A8A");
OfficeColor tint = OfficeColor.Parse("#F3F5FD");
OfficeColor good = OfficeColor.Parse("#1B7F4D");
OfficeColor bad = OfficeColor.Parse("#C0392B");

var options = new PdfCreateOptions {
    DefaultFontSize = Pt(10),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = "Sales report, third quarter 2026", Author = "Marlow Outdoor" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(44), Top = Pt(44), Right = Pt(44), Bottom = Pt(56) } }
};

double sold = regions.Sum(region => region.Sold);
double before = regions.Sum(region => region.LastYear);
double target = regions.Sum(region => region.Target);

PdfDocument.Create(pdf => pdf.Page(page => page
    .Footer(footer => footer.FontSize(Pt(8)).Color(muted).Zones("Marlow Outdoor · Sales report", null, "Page {page} of {pages}"))
    .Content(content => {
        content.Paragraph(p => p.AddText("Third quarter 2026").Bold().Color(accent), style: Space(2));
        content.Title("Sales report");
        content.Paragraph(p => p.AddText("Sales grew in four of five regions. September was the best month so far, and Italy needs a plan before the winter season.")
            .FontSize(Pt(11.5)).Color(muted), style: Space(14));

        content.Row(row => {
            row.Gap(Pt(12));
            row.RelativeColumn(c => Figure(c, "Sales this year", $"€{sold / 1000:0.00}m", Change(sold, before) + " on last year", good));
            row.RelativeColumn(c => Figure(c, "Share of target", $"{sold / target:P1}", $"€{(target - sold):N0}k to go", muted));
            row.RelativeColumn(c => Figure(c, "Best month", "September", $"€{thisYear[^1]:N0}k", muted));
        });

        content.H2("Sales by month");
        content.Paragraph("Thousands of euros, compared with the same month last year.", color: muted, style: Space(4));
        content.Drawing(Chart(OfficeChartType.Line, months, 507, 215,
            new OfficeSeries("2025", lastYear) { Color = soft }, new OfficeSeries("2026", thisYear) { Color = accent }),
            style: new PdfDrawingStyle { AltText = "Line chart: sales in 2026 are above 2025 in every month, from 412 in January to 618 in September." });

        content.H2("Sales by region");
        content.Drawing(Chart(OfficeChartType.ColumnClustered, regions.Select(r => r.Name).ToArray(), 507, 205,
            new OfficeSeries("Target", regions.Select(r => r.Target)) { Color = soft }, new OfficeSeries("Sold", regions.Select(r => r.Sold)) { Color = accent }),
            style: new PdfDrawingStyle { AltText = "Column chart: sales and target for each region." });

        content.PageBreak();
        content.H1("Regions in detail");
        content.Paragraph("Thousands of euros, January to September.", color: muted, style: Space(6));

        var rows = new List<string[]> { new[] { "Region", "Sold", "Last year", "Change", "Target", "Of target", "" } };
        rows.AddRange(regions.Select(r => new[] {
            r.Name, Number(r.Sold), Number(r.LastYear), Change(r.Sold, r.LastYear), Number(r.Target), $"{r.Sold / r.Target:P0}", ""
        }));
        rows.Add(new[] { "Total", Number(sold), Number(before), Change(sold, before), Number(target), $"{sold / target:P0}", "" });

        var style = new PdfTableStyle {
            HeaderRowCount = 1,
            BorderColor = null,
            BandedRowFill = null,
            HeaderBold = true,
            HeaderTextColor = muted,
            HeaderSeparatorColor = ink,
            HeaderSeparatorWidth = Pt(1),
            HeaderFill = null,
            FooterFill = null,
            FooterRowCount = 1,
            FooterBold = true,
            FooterSeparatorColor = ink,
            FooterSeparatorWidth = Pt(1),
            RowSeparatorColor = OfficeColor.Parse("#DFE3F2"),
            RowSeparatorWidth = Pt(0.5),
            CellPaddingLeft = Pt(8),
            CellPaddingRight = Pt(8),
            CellPaddingTop = Pt(7),
            CellPaddingBottom = Pt(7),
            ColumnWidthWeights = new List<double> { 2.2, 1, 1.1, 1.1, 1, 1.2, 1.5 },
            Alignments = Enumerable.Range(0, 7).Select(i => i == 0 ? OfficeAlignment.Left : OfficeAlignment.Right).ToList()
        };
        // The bar in the last column shows how close each region is to its target.
        for (int i = 0; i < regions.Length; i++) {
            style.SetCellDataBar(i + 1, 6, new PdfCellDataBar { Color = soft, Ratio = Math.Min(1, regions[i].Sold / regions[i].Target) });
        }
        content.Table(rows, new PdfTableOptions { Style = style });

        content.Spacer(Pt(20));
        content.H2("What to do next");
        content.Spacer(Pt(6));
        content.Row(row => {
            row.Gap(Pt(12));
            row.RelativeColumn(c => Note(c, good, "Keep", "Iberia grew 27% after two new distributors joined. Offer the same terms in Portugal."));
            row.RelativeColumn(c => Note(c, accent, "Try", "Move the autumn catalogue to August. Orders followed it by two weeks this year."));
            row.RelativeColumn(c => Note(c, bad, "Fix", "Italy lost its largest retailer in May. Agree a replacement before the winter orders close."));
        });
    })), options).Save("pdf-sales-report.pdf");

void Figure(PdfContentBuilder column, string label, string value, string note, OfficeColor noteColor) => column.Panel(panel => panel
    .Paragraph(p => p.AddText(label).FontSize(Pt(9)).Color(muted), style: Space(2))
    .Paragraph(p => p.AddText(value).Bold().FontSize(Pt(20)), style: Space(2))
    .Paragraph(p => p.AddText(note).FontSize(Pt(9)).Color(noteColor), style: Space(0)),
    new PdfPanelStyle { Background = tint, CornerRadius = Pt(6), Padding = OfficeInsets.Uniform(Pt(12)) });

void Note(PdfContentBuilder column, OfficeColor color, string title, string text) => column.Panel(panel => panel
    .Paragraph(p => p.AddText(title).Bold().Color(color), style: Space(3))
    .Paragraph(text, style: Space(0)),
    new PdfPanelStyle { TopBorder = new PdfPanelBorder { Color = color, Width = Pt(2.5) }, Padding = new OfficeInsets(Pt(0), Pt(10), Pt(6), Pt(4)) });

OfficeDrawing Chart(OfficeChartType type, string[] categories, double width, double height, params OfficeSeries[] series) =>
    OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(type, new OfficeChartData(categories, series)) {
        Width = Pt(width),
        Height = Pt(height),
        Layout = new OfficeChartLayout { LegendPosition = OfficeChartLegendPosition.Top, ShowMarkers = false, BarGapWidthPercent = 70, VerticalAxisNumberFormat = "#,##0" },
        Style = new OfficeChartStyle { ShowBorder = false, ShowBackground = false, GridlineColor = OfficeColor.Parse("#E4E7F3"), TextColor = ink, MutedTextColor = muted }
    }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });

static string Change(double now, double then) => (now / then - 1).ToString("+0.0%;-0.0%", CultureInfo.InvariantCulture);
static string Number(double value) => value.ToString("N0", CultureInfo.InvariantCulture);
static PdfParagraphStyle Space(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);

record Region(string Name, double Sold, double LastYear, double Target);
