using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class LayoutEditing {
        public static void Example_LayoutEditing(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Layout editing helpers");
            string filePath = Path.Combine(folderPath, "Layout Editing.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Cleanup", OfficeLength.Inches(11), OfficeLength.Inches(8.5));

            VisioShape intake = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "intake", OfficeLength.Inches(2), OfficeLength.Inches(6), "Receive request from customer");
            VisioShape review = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("process"), "review", OfficeLength.Inches(6), OfficeLength.Inches(5.2), "Review documentation and assign owner");
            VisioShape approve = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("decision"), "approve", OfficeLength.Inches(9), OfficeLength.Inches(4.1), "Approved?");
            VisioShape archive = page.AddStencilShapeAtPin(VisioStencils.Flowchart.Get("data"), "archive", OfficeLength.Inches(5), OfficeLength.Inches(1.8), "Archive case data");

            foreach (VisioShape shape in new[] { intake, review, approve, archive }) {
                shape.Data["CleanUp"] = "Yes";
            }

            VisioConnector intakeReview = page.AddConnector(intake, review, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .PlaceLabelAt(6, 5.2, width: 0.2, height: 0.1);
            intakeReview.EndArrow = OfficeLineMarkerKind.Triangle;
            intakeReview.Label = "review";
            VisioConnector reviewApprove = page.AddConnector(review, approve, ConnectorKind.Dynamic, VisioSide.Right, VisioSide.Left)
                .PlaceLabel(0.55, offsetY: 0.15, width: 0.2, height: 0.1);
            reviewApprove.EndArrow = OfficeLineMarkerKind.Triangle;
            reviewApprove.Label = "decision";
            VisioConnector approveArchive = page.AddConnector(approve, archive, ConnectorKind.Dynamic, VisioSide.Bottom, VisioSide.Top)
                .PlaceLabel(0.55, offsetX: 0.1, width: 0.2, height: 0.1);
            approveArchive.EndArrow = OfficeLineMarkerKind.Triangle;
            approveArchive.Label = "store";

            page.SelectWithData("CleanUp", "Yes")
                .ResizeToText(new OfficeFontInfo("Calibri", 11), horizontalPadding: 0.3, verticalPadding: 0.16)
                .Stroke(Color.FromRgb(0, 120, 212), OfficeLength.Inches(0.02));

            page.SelectShapes(shape => shape.Id == "intake" || shape.Id == "review" || shape.Id == "approve")
                .Align(VisioVerticalAlignment.Middle)
                .DistributeHorizontally();

            page.SelectByMaster("Decision")
                .Fill(Color.FromRgb(255, 242, 204))
                .Stroke(Color.FromRgb(191, 144, 0), OfficeLength.Inches(0.02));

            page.PolishDiagram(new VisioDiagramPolishOptions {
                MaxConnectorLabelWidth = 1.4,
                FitHorizontalMargin = 0.6,
                FitVerticalMargin = 0.45
            });
            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
