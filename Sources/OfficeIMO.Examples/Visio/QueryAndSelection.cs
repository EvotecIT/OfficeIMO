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

            VisioShape intake = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(0.8), OfficeLength.Inches(2), "Receive request", "intake");
            VisioShape review = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(3.8), OfficeLength.Inches(2), "Review request", "review");
            VisioShape decision = page.AddStencilShape(VisioStencils.Flowchart.Get("decision"), OfficeLength.Inches(7), OfficeLength.Inches(1.8), "Approved?", "approved");
            VisioShape archive = page.AddStencilShape(VisioStencils.Flowchart.Get("data"), OfficeLength.Inches(6.8), OfficeLength.Inches(4.5), "Archive", "archive");

            page.AddConnector(intake, review, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left, EndArrow = OfficeLineMarkerKind.Triangle });
            page.AddConnector(review, decision, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left, EndArrow = OfficeLineMarkerKind.Triangle });
            page.AddConnector(decision, archive, new VisioConnectorOptions { StartSide = VisioSide.Bottom, EndSide = VisioSide.Top, EndArrow = OfficeLineMarkerKind.Triangle });

            intake.SetShapeData("Owner", "Operations");
            review.SetShapeData("Owner", "Operations");
            decision.SetShapeData("Owner", "Compliance");
            archive.SetShapeData("Owner", "Records");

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
