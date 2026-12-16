using OfficeIMO.Visio;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class HyperlinkEditing {
        public static void Example_HyperlinkEditing(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Hyperlink editing");
            string filePath = Path.Combine(folderPath, "Hyperlink Editing.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Linked Architecture", OfficeLength.Inches(11), OfficeLength.Inches(8.5));

            VisioShape portal = page.AddRectangle(OfficeLength.Inches(0.9), OfficeLength.Inches(2.5), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "Portal");
            VisioShape api = page.AddRectangle(OfficeLength.Inches(4.4), OfficeLength.Inches(2.5), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "API");
            VisioShape runbook = page.AddRectangle(OfficeLength.Inches(7.9), OfficeLength.Inches(2.5), OfficeLength.Inches(2.2), OfficeLength.Inches(1), "Runbook");

            portal.FillColor = Color.LightYellow;
            portal.AddHyperlink("https://github.com/EvotecIT/OfficeIMO", "OfficeIMO repository");

            VisioConnector portalToApi = page.AddConnector(portal, api, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left });
            portalToApi.Label = "OpenAPI";
            portalToApi.PlaceLabel(0.5, OfficeLength.Inches(0), OfficeLength.Inches(0.25));
            portalToApi.AddHyperlink("https://example.org/openapi.json", "API contract");

            VisioConnector apiToRunbook = page.AddConnector(api, runbook, new VisioConnectorOptions { StartSide = VisioSide.Right, EndSide = VisioSide.Left });
            apiToRunbook.Label = "Escalation";
            apiToRunbook.PlaceLabel(0.5, OfficeLength.Inches(0), OfficeLength.Inches(0.25));
            apiToRunbook.AddHyperlink("https://example.org/runbook", "Runbook");

            page.SelectWithHyperlinks().Stroke(Color.DodgerBlue, OfficeLength.Inches(0.02));
            page.SelectConnectorsWithHyperlinks().Arrows(null, OfficeLineMarkerKind.Triangle);

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
