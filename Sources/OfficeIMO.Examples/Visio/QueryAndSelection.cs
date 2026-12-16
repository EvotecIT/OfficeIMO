using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class QueryAndSelection {
        public static void Example_QueryAndSelection(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Query and selection editing");
            string filePath = Path.Combine(folderPath, "Query And Selection.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Ownership", OfficeLength.Inches(11), OfficeLength.Inches(8.5));

            VisioShape intake = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "intake", OfficeLength.Inches(2), OfficeLength.Inches(6), "Receive request");
            VisioShape review = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "review", OfficeLength.Inches(5), OfficeLength.Inches(6), "Review request");
            VisioShape decision = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("decision"), "approved", OfficeLength.Inches(8), OfficeLength.Inches(6), "Approved?");
            VisioShape archive = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("data"), "archive", OfficeLength.Inches(8), OfficeLength.Inches(3.5), "Archive");

            page.AddConnector(intake, review, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left).EndArrow = OfficeLineMarkerKind.Triangle;
            page.AddConnector(review, decision, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left).EndArrow = OfficeLineMarkerKind.Triangle;
            page.AddConnector(decision, archive, ConnectorKind.Dynamic, VisioSide.Bottom, VisioSide.Top).EndArrow = OfficeLineMarkerKind.Triangle;

            intake.Data["Owner"] = "Operations";
            review.Data["Owner"] = "Operations";
            decision.Data["Owner"] = "Compliance";
            archive.Data["Owner"] = "Records";

            page.SelectWithData("Owner", "Operations")
                .Fill(Color.FromRgb(224, 244, 255))
                .Stroke(Color.FromRgb(0, 120, 212), OfficeLength.Inches(0.02))
                .Text(shape => shape.Text + "\n(Operations)");

            page.SelectByMaster("Decision")
                .Fill(Color.FromRgb(255, 242, 204))
                .Stroke(Color.FromRgb(191, 144, 0), OfficeLength.Inches(0.02));

            page.SelectOutgoingConnectors(review)
                .Stroke(Color.FromRgb(0, 120, 212), OfficeLength.Inches(0.025))
                .Arrows(null, OfficeLineMarkerKind.Triangle)
                .Label("handoff");

            page.SelectConnectors(connector => connector.EndShape is { } target && target.Data.TryGetValue("Owner", out string? owner) && owner == "Records")
                .Stroke(Color.FromRgb(91, 155, 213), dashStyle: OfficeStrokeDashStyle.Dash);

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
