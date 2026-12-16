using OfficeIMO.Visio;
using OfficeIMO.Visio.Stencils;
using Color = OfficeIMO.OfficeColor;

namespace OfficeIMO.Examples.Visio {
    public static class ContainerEditing {
        public static void Example_ContainerEditing(string folderPath, bool openVisio) {
            Console.WriteLine("[*] Visio - Container editing");
            string filePath = Path.Combine(folderPath, "Container Editing.vsdx");

            VisioDocument document = VisioDocument.Create(filePath);
            VisioPage page = document.AddPage("Application Containers", OfficeLength.Inches(11), OfficeLength.Inches(8.5));

            VisioShape api = page.AddStencilShape(VisioStencils.Network.Get("server"), OfficeLength.Inches(2.3), OfficeLength.Inches(2.6), "API", "api");
            VisioShape worker = page.AddStencilShape(VisioStencils.Network.Get("server"), OfficeLength.Inches(5.3), OfficeLength.Inches(2.6), "Worker", "worker");
            VisioShape queue = page.AddStencilShape(VisioStencils.Flowchart.Get("data"), OfficeLength.Inches(3.3), OfficeLength.Inches(4.4), "Queue", "queue");

            page.AddConnector(api, queue, new VisioConnectorOptions { StartSide = VisioSide.Bottom, EndSide = VisioSide.Top, Label = "publish" });
            page.AddConnector(queue, worker, new VisioConnectorOptions { StartSide = VisioSide.Top, EndSide = VisioSide.Bottom, Label = "consume" });

            VisioShape container = page.AddContainer("app-tier", "Application tier", new[] { api, worker, queue }, new VisioContainerOptions {
                Margin = OfficeLength.Inches(0.35),
                HeadingHeight = OfficeLength.Inches(0.4),
                FillColor = Color.LightCyan,
                StrokeColor = Color.DodgerBlue
            });
            container.SetUserCell("OfficeIMO.Role", "Tier", "STR", prompt: "Semantic role");

            page.SelectContainers().Stroke(Color.DodgerBlue, OfficeLength.Inches(0.02));
            page.SelectWithUserCell("OfficeIMO.Role", "Tier").UserCell("OfficeIMO.Reviewed", "Yes", "STR");

            document.Save();

            if (openVisio) {
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(filePath) { UseShellExecute = true });
            }
        }
    }
}
