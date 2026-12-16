using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;

namespace OfficeIMO.Examples.Visio {
    public static class ConnectorRouting {
        public static void Example_ConnectorRouting(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Connector routing");
            string filePath = Path.Combine(folderPath, "Visio Connector Routing.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioStyleTheme theme = VisioStyleTheme.Technical();
            VisioPage page = document.AddPage("Routing", OfficeLength.Inches(11), OfficeLength.Inches(8.5));
            page.PlacementStyle = VisioPlacementStyle.HierarchyLeftToRightMiddle;
            page.PlacementDepth = VisioPlacementDepth.Medium;
            page.PlacementFlip = VisioPlacementFlip.Horizontal | VisioPlacementFlip.Rotate90;
            page.MoveShapesAwayOnDrop = true;
            page.ResizePageToFitLayout = true;
            page.EnableLayoutGrid = true;
            page.LayoutGridSizing(OfficeLength.Inches(1.2), OfficeLength.Inches(0.45));
            page.ConnectorRouteStyle = VisioPageRouteStyle.FlowchartTopToBottom;
            page.ConnectorRouteAppearance = VisioLineRouteExtension.Straight;
            page.LineJumpStyle = VisioLineJumpStyle.Gap;
            page.LineJumpCode = VisioLineJumpCode.DisplayOrder;
            page.HorizontalLineJumpDirection = VisioHorizontalLineJumpDirection.Up;
            page.VerticalLineJumpDirection = VisioVerticalLineJumpDirection.Right;
            page.ConnectorSpacing(OfficeLength.Inches(0.25), OfficeLength.Inches(0.45));

            VisioShape intake = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(0.8), OfficeLength.Inches(1.8), "Intake", "intake");
            VisioShape review = page.AddStencilShape(VisioStencils.Flowchart.Get("decision"), OfficeLength.Inches(4.5), OfficeLength.Inches(1.6), "Needs review?", "review");
            VisioShape approve = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(7.8), OfficeLength.Inches(1.8), "Approve", "approve");
            VisioShape rework = page.AddStencilShape(VisioStencils.Flowchart.Get("process"), OfficeLength.Inches(4.3), OfficeLength.Inches(4.9), "Rework", "rework");
            VisioShape archive = page.AddStencilShape(VisioStencils.Flowchart.Get("data"), OfficeLength.Inches(7.8), OfficeLength.Inches(4.9), "Archive", "archive");
            review.PlacementStyle = VisioPlacementStyle.HierarchyLeftToRightMiddle;
            review.PlacementFlip = VisioPlacementFlip.Horizontal | VisioPlacementFlip.Rotate90;
            review.PlowCode = VisioShapePlowCode.Always;
            archive.AllowHorizontalConnectorRoutingThrough = false;
            archive.AllowVerticalConnectorRoutingThrough = false;

            page.SelectShapes(shape => shape.MasterNameU != null).Style(theme.Primary);
            review.ApplyStyle(theme.Decision);
            archive.ApplyStyle(theme.Success);

            page.AddConnector(intake, review, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left })
                .RouteOrthogonal()
                .ApplyStyle(theme.DataConnector);

            VisioConnector yes = page.AddConnector(review, approve, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left })
                .RouteOrthogonal()
                .ApplyStyle(theme.Connector)
                .PlaceLabel(0.58, offsetY: OfficeLength.Inches(0.2));
            yes.Label = "yes";
            yes.RouteStyle = VisioPageRouteStyle.FlowchartLeftToRight;
            yes.RouteAppearance = VisioLineRouteExtension.Curved;
            yes.LineJumpStyle = VisioLineJumpStyle.Square;
            yes.LineJumpCode = VisioConnectorLineJumpCode.Always;
            yes.HorizontalJumpDirection = VisioHorizontalLineJumpDirection.Up;
            yes.VerticalJumpDirection = VisioVerticalLineJumpDirection.Right;
            yes.RerouteBehavior = VisioConnectorRerouteBehavior.OnCrossover;

            VisioConnector no = page.AddConnector(review, rework, new VisioConnectorOptions { StartSide = VisioSide.Bottom, EndSide = VisioSide.Top })
                .RouteOrthogonal(VisioConnectorRouteStyle.VerticalThenHorizontal, OfficeLength.Inches(-0.25))
                .ApplyStyle(theme.ControlConnector)
                .PlaceLabel(0.55, offsetX: OfficeLength.Inches(-0.35));
            no.Label = "no";

            page.AddConnector(rework, archive, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left })
                .RouteThrough(VisioConnectorWaypoint.At(OfficeLength.Inches(7.2), OfficeLength.Inches(3.1)), VisioConnectorWaypoint.At(OfficeLength.Inches(7.2), OfficeLength.Inches(3.9)))
                .ApplyStyle(theme.ControlConnector);

            page.FitToContent(OfficeLength.Inches(0.7), OfficeLength.Inches(0.55));
            document.Save();
            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
