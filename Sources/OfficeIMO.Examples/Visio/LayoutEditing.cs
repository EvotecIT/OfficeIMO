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

            VisioShape intake = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(0.8), OfficeLength.Inches(2), "Receive request from customer", "intake");
            VisioShape review = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(4.8), OfficeLength.Inches(2.8), "Review documentation and assign owner", "review");
            VisioShape approve = page.AddStencilShape(VisioStencils.Flowchart.Get("decision"), OfficeLength.Inches(8), OfficeLength.Inches(3.7), "Approved?", "approve");
            VisioShape archive = page.AddStencilShape(VisioStencils.Flowchart.Get("data"), OfficeLength.Inches(3.8), OfficeLength.Inches(6.2), "Archive case data", "archive");

            foreach (VisioShape shape in new[] { intake, review, approve, archive }) {
                shape.SetShapeData("CleanUp", "Yes");
            }

            VisioConnector intakeReview = page.AddConnector(intake, review, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left })
                .PlaceLabelAt(OfficeLength.Inches(6), OfficeLength.Inches(5.2), width: OfficeLength.Inches(0.2), height: OfficeLength.Inches(0.1));
            intakeReview.EndArrow = OfficeLineMarkerKind.Triangle;
            intakeReview.Label = "review";
            VisioConnector reviewApprove = page.AddConnector(review, approve, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left })
                .PlaceLabel(0.55, offsetY: OfficeLength.Inches(0.15), width: OfficeLength.Inches(0.2), height: OfficeLength.Inches(0.1));
            reviewApprove.EndArrow = OfficeLineMarkerKind.Triangle;
            reviewApprove.Label = "decision";
            VisioConnector approveArchive = page.AddConnector(approve, archive, new VisioConnectorOptions { StartSide = VisioSide.Bottom, EndSide = VisioSide.Top })
                .PlaceLabel(0.55, offsetX: OfficeLength.Inches(0.1), width: OfficeLength.Inches(0.2), height: OfficeLength.Inches(0.1));
            approveArchive.EndArrow = OfficeLineMarkerKind.Triangle;
            approveArchive.Label = "store";

            page.SelectWithData("CleanUp", "Yes")
                .ResizeToText(new OfficeFontInfo("Calibri", 11), horizontalPadding: OfficeLength.Inches(0.3), verticalPadding: OfficeLength.Inches(0.16))
                .Stroke(Color.FromRgb(0, 120, 212), OfficeLength.Inches(0.02));

            page.SelectShapes(shape => shape.Id == "intake" || shape.Id == "review" || shape.Id == "approve")
                .Align(VisioVerticalAlignment.Middle)
                .DistributeHorizontally();

            page.SelectByMaster("Decision")
                .Fill(Color.FromRgb(255, 242, 204))
                .Stroke(Color.FromRgb(191, 144, 0), OfficeLength.Inches(0.02));

            page.PolishDiagram(new VisioDiagramPolishOptions {
                MaxConnectorLabelWidth = OfficeLength.Inches(1.4),
                FitHorizontalMargin = OfficeLength.Inches(0.6),
                FitVerticalMargin = OfficeLength.Inches(0.45)
            });
            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
