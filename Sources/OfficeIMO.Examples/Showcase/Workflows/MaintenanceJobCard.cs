using OfficeIMO.Pdf;

namespace OfficeIMO.Examples.Showcase.Workflows {
    /// <summary>Creates a fillable maintenance job card with named work, outcome and handover fields.</summary>
    internal static class MaintenanceJobCard {
        internal static void Create(string folder) {
            OfficeColor muted = OfficeTheme.Default.Palette.TextMuted;
            PdfDocument pdfWithInfo = PdfDocument.Create(pdf => pdf.Content(content => {
                content.Title("Maintenance job card")
                    .Paragraph(p => p.AddText("Northwind · Workplace operations · Form WO-07").FontSize(OfficeLength.Points(9)), color: muted)
                    .PanelParagraph(p => { p.AddText("Scope").Bold(); p.AddText("\nRecord the authorised work and its result. Follow the site safety procedure and stop if the equipment is not isolated."); })
                    .H2("Work order");
                EquipmentInspection.Field(content, "Reference and asset", c => c.TextField("job-reference", width: OfficeLength.Points(300), fontSize: OfficeLength.Points(11), value: "WO-018 / ROOM-04", style: EquipmentInspection.Named("Reference and asset")));
                EquipmentInspection.Field(content, "Assigned technician", c => c.TextField("technician", width: OfficeLength.Points(300), fontSize: OfficeLength.Points(11), style: EquipmentInspection.Named("Assigned technician")));
                EquipmentInspection.Field(content, "Planned work", c => c.TextField("planned-work", width: OfficeLength.Points(450), height: OfficeLength.Points(48), fontSize: OfficeLength.Points(11),
                    value: "Inspect the meeting-room display and record the connection test.", style: EquipmentInspection.Named("Planned work", multiline: true)));
                content.H2("Record the result");
                EquipmentInspection.Field(content, "Work completed", c => c.TextField("completed-work", width: OfficeLength.Points(450), height: OfficeLength.Points(48), fontSize: OfficeLength.Points(11), style: EquipmentInspection.Named("Work completed", multiline: true)));
                EquipmentInspection.Field(content, "Outcome", c => c.ChoiceField("outcome", new[] { "Awaiting work", "Completed", "Follow-up needed" }, value: "Awaiting work", width: OfficeLength.Points(260), fontSize: OfficeLength.Points(11), style: EquipmentInspection.Named("Outcome")));
                EquipmentInspection.Check(content, "handover-acknowledged", "Handover acknowledged");
                EquipmentInspection.Field(content, "Follow-up owner and date", c => c.TextField("follow-up", width: OfficeLength.Points(450), fontSize: OfficeLength.Points(11), style: EquipmentInspection.Named("Follow-up owner and date")));
            }), new PdfCreateOptions { PageSetup = { Footer = { Show = true } } });
            pdfWithInfo.UpdateProperties(new PdfDocumentProperties { Title = "Maintenance job card", Author = "OfficeIMO" });
            pdfWithInfo.Save(Path.Combine(folder, "example.pdf"));
        }
    }
}
