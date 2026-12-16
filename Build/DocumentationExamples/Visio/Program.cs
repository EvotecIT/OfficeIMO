#region QuickStart
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;

using var document = VisioDocument.Create("Flow.vsdx");
document.Properties.Title = "Approval flow";
var page = document.AddPage("Page-1");
page.AddTitle("Approval flow");
var start = page.AddRectangle(OfficeLength.Inches(0.5), OfficeLength.Inches(1.5),
    OfficeLength.Inches(2), OfficeLength.Inches(1), "Start").Bold();
var decision = page.AddDiamond(OfficeLength.Inches(3), OfficeLength.Inches(1),
    OfficeLength.Inches(2), OfficeLength.Inches(2), "Approved?");
var end = page.AddEllipse(OfficeLength.Inches(6), OfficeLength.Inches(1.5),
    OfficeLength.Inches(2), OfficeLength.Inches(1), "Done");
page.AddConnector(start, decision, new VisioConnectorOptions {
    Kind = OfficeConnectorKind.Elbow, StartSide = VisioSide.Right, EndSide = VisioSide.Left,
    EndArrow = OfficeLineMarkerKind.Triangle
});
page.AddConnector(decision, end, new VisioConnectorOptions {
    Kind = OfficeConnectorKind.Elbow, StartSide = VisioSide.Right, EndSide = VisioSide.Left,
    EndArrow = OfficeLineMarkerKind.Triangle, Label = "Yes"
});
document.Save();
#endregion
