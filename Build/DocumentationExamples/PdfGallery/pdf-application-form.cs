// dotnet add package OfficeIMO.Pdf
using OfficeIMO;
using OfficeIMO.Pdf;

OfficeColor ink = OfficeColor.Parse("#1F2933");
OfficeColor accent = OfficeColor.Parse("#7A3E9D");
OfficeColor muted = OfficeColor.Parse("#5E6B78");
OfficeColor tint = OfficeColor.Parse("#F8F4FB");
OfficeColor border = OfficeColor.Parse("#C9BBD4");

var options = new PdfCreateOptions {
    DefaultFontSize = Pt(10),
    DefaultTextColor = ink,
    Language = "en-GB",
    Properties = { Title = "Workshop membership application", Author = "Old Mill Makerspace" },
    PageSetup = { Size = OfficePageSizes.A4, Margins = { Left = Pt(50), Top = Pt(46), Right = Pt(50), Bottom = Pt(56) } }
};

PdfDocument.Create(pdf => pdf.Page(page => page
    .BackgroundLeftBand(Pt(12), accent)
    .Footer(footer => footer.FontSize(Pt(8)).Color(muted).Zones("Old Mill Makerspace · Form M-01", null, "Fields marked * are required"))
    .Content(content => {
        content.Paragraph(p => p.AddText("Old Mill Makerspace").Bold().Color(accent), style: Space(2));
        content.Title("Membership application");
        content.Paragraph("Fill in this form on screen, save it and send it to members@oldmill.example. We reply within three working days.", color: muted, style: Space(10));

        Heading(content, "About you");
        content.Row(row => {
            row.Gap(Pt(16));
            row.RelativeColumn(c => Text(c, "First name *", "Applicant.FirstName", required: true));
            row.RelativeColumn(c => Text(c, "Last name *", "Applicant.LastName", required: true));
        });
        content.Row(row => {
            row.Gap(Pt(16));
            row.RelativeColumn(c => Text(c, "Email *", "Applicant.Email", required: true));
            row.RelativeColumn(c => Text(c, "Phone", "Applicant.Phone"));
        });

        Heading(content, "Membership");
        content.Row(row => {
            row.Gap(Pt(16));
            row.RelativeColumn(c => {
                Label(c, "Plan");
                c.ChoiceField("Membership.Plan", new[] { "Evenings, €28 a month", "Full access, €45 a month", "Family, €70 a month" },
                    "Full access, €45 a month", Pt(239), Pt(24), fontSize: Pt(10), style: Field("Plan"));
            });
            row.RelativeColumn(c => Text(c, "Start date (dd/mm/yyyy)", "Membership.Start"));
        });
        Label(content, "Workshops you want to use");
        content.Row(row => {
            row.Gap(Pt(6));
            foreach (string workshop in new[] { "Wood", "Metal", "Textiles", "Electronics" }) {
                row.FixedColumn(Pt(14), c => c.CheckBox($"Workshop.{workshop}", size: Pt(13), style: Field(workshop)));
                row.RelativeColumn(c => c.Paragraph(workshop));
            }
        });

        Heading(content, "Experience");
        Label(content, "How much have you worked with power tools?");
        content.RadioButtonGroup("Experience.Level", new[] { "Never", "A few times", "Often" }, "Never", Pt(12), style: Field("Experience with power tools"));
        Label(content, "What would you like to make?");
        PdfFormFieldStyle notes = Field("Project description");
        notes.IsMultiline = true;
        content.TextField("Experience.Project", Pt(495), Pt(78), fontSize: Pt(10), style: notes);

        content.Spacer(Pt(12));
        content.Panel(panel => panel.Row(row => row
            .Gap(Pt(8))
            .FixedColumn(Pt(16), c => c.CheckBox("Consent.SafetyRules", size: Pt(14), style: Field("I accept the workshop safety rules", required: true)))
            .RelativeColumn(c => c.Paragraph("I have read the workshop safety rules and will complete the introduction before I use any machine. *", style: Space(0)))),
            new PdfPanelStyle { Background = tint, CornerRadius = Pt(6), Padding = OfficeInsets.Uniform(Pt(12)) });
    })), options).Save("pdf-application-form.pdf");

void Heading(PdfContentBuilder content, string text) => content.H2(text, new PdfHeadingStyle {
    FontSize = Pt(14), Color = accent, SpacingBefore = Pt(12), SpacingAfter = Pt(6)
});

void Label(PdfContentBuilder content, string text) =>
    content.Paragraph(p => p.AddText(text).FontSize(Pt(9)).Color(muted), style: Space(3));

void Text(PdfContentBuilder column, string label, string name, bool required = false) {
    Label(column, label);
    column.TextField(name, Pt(239), Pt(24), fontSize: Pt(10), spacingAfter: Pt(8), style: Field(label.TrimEnd(' ', '*'), required));
}

// AlternateName is what a screen reader says for the field.
PdfFormFieldStyle Field(string name, bool required = false) => new() {
    AlternateName = name,
    IsRequired = required,
    BackgroundColor = OfficeColor.White,
    BorderColor = border,
    BorderWidth = Pt(1),
    CornerRadius = Pt(3),
    TextColor = ink,
    MarkColor = accent
};

static PdfParagraphStyle Space(double after) => new() { SpacingBefore = Pt(0), SpacingAfter = Pt(after) };
static OfficeLength Pt(double points) => OfficeLength.Points(points);
